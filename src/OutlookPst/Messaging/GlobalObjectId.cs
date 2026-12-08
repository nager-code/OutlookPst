using System;
using System.IO;
using System.Text;

namespace PstBuilder.Messaging
{
    /// <summary>
    /// In plain words: the number that tells Outlook that an invitation, its updates, its answers and the
    /// calendar entry are all about the same meeting.
    /// Builds the value of PidLidGlobalObjectId (MS-OXOCAL 2.2.1.27) from the UID of an iCalendar event.
    /// </summary>
    public static class GlobalObjectId
    {
        // The bytes every global object id starts with.
        private static readonly byte[] Header =
        {
            0x04, 0x00, 0x00, 0x00, 0x82, 0x00, 0xE0, 0x00, 0x74, 0xC5, 0xB7, 0x10, 0x1A, 0x82, 0xE0, 0x08,
        };

        /// <summary>
        /// Builds the id for an iCalendar UID. A UID that Outlook made is the id itself, written in hex;
        /// any other UID is wrapped, so the same UID always gives the same id.
        /// </summary>
        public static byte[] FromUid(string uid)
        {
            if (uid == null) throw new ArgumentNullException(nameof(uid));

            byte[]? own = TryParseHex(uid.Trim());
            if (own != null && own.Length >= 40 && StartsWithHeader(own))
            {
                // The four bytes after the header name one occurrence of a series; the id of the meeting
                // as a whole has them cleared.
                Array.Clear(own, 16, 4);
                return own;
            }

            byte[] text = Encoding.ASCII.GetBytes(uid);
            using var ms = new MemoryStream();
            using var w = new BinaryWriter(ms);
            w.Write(Header);
            w.Write(0);                                   // the occurrence: none
            w.Write(0L);                                  // creation time: not known
            w.Write(0L);                                  // reserved
            w.Write(12 + text.Length + 1);                // size of what follows
            w.Write(Encoding.ASCII.GetBytes("vCal-Uid")); // marks a wrapped UID
            w.Write(1);
            w.Write(text);
            w.Write((byte)0);
            w.Flush();
            return ms.ToArray();
        }

        private static bool StartsWithHeader(byte[] id)
        {
            for (int i = 0; i < Header.Length; i++)
                if (id[i] != Header[i]) return false;
            return true;
        }

        private static byte[]? TryParseHex(string text)
        {
            if (text.Length == 0 || text.Length % 2 != 0) return null;
            var bytes = new byte[text.Length / 2];
            for (int i = 0; i < bytes.Length; i++)
            {
                int high = HexValue(text[2 * i]), low = HexValue(text[2 * i + 1]);
                if (high < 0 || low < 0) return null;
                bytes[i] = (byte)(high << 4 | low);
            }
            return bytes;
        }

        private static int HexValue(char c) =>
            c >= '0' && c <= '9' ? c - '0' : c >= 'a' && c <= 'f' ? c - 'a' + 10 : c >= 'A' && c <= 'F' ? c - 'A' + 10 : -1;
    }
}
