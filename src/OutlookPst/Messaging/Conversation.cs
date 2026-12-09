using System;
using System.Security.Cryptography;
using System.Text;

namespace OutlookPst.Messaging;

/// <summary>
/// Helpers for the two properties a conversation is built from: the topic (the subject without its
/// "RE:" and "FW:" prefixes) and the index (a 22-byte header naming the conversation, followed by
/// 5 bytes per reply). MS-OXOMSG 2.2.1.2 and 2.2.1.3.
/// </summary>
public static class Conversation
{
    /// <summary>The size in bytes of a conversation index header.</summary>
    public const int IndexHeaderSize = 22;

    /// <summary>
    /// Removes the reply and forward prefixes from a subject: any number of leading prefixes of one to
    /// three letters followed by a colon, such as "RE:", "FW:", "SV:" or "AW:".
    /// </summary>
    public static string StripSubjectPrefixes(string subject)
    {
        string text = subject ?? string.Empty;
        int start = SkipWhiteSpace(text, 0);
        while (true)
        {
            // A prefix is one to three letters and a colon, so only the next four characters matter;
            // looking no further keeps a subject of many prefixes from being read again for each.
            int colon = -1;
            for (int i = start; i < text.Length && i <= start + 3; i++)
            {
                if (text[i] == ':') { colon = i; break; }
                if (!char.IsLetter(text[i])) break;
            }
            if (colon <= start) return start == 0 ? text : text.Substring(start);
            start = SkipWhiteSpace(text, colon + 1);
        }
    }

    private static int SkipWhiteSpace(string text, int index)
    {
        while (index < text.Length && char.IsWhiteSpace(text[index])) index++;
        return index;
    }

    /// <summary>
    /// Builds the conversation index of the first message of a conversation: the six most significant
    /// bytes of the time as a FILETIME, then the 16 bytes identifying the conversation.
    /// </summary>
    /// <param name="timeUtc">The time of the message (UTC).</param>
    /// <param name="conversation">The id shared by all messages of the conversation.</param>
    public static byte[] CreateIndex(DateTime timeUtc, Guid conversation)
    {
        long fileTime = timeUtc.ToFileTimeUtc();
        var index = new byte[IndexHeaderSize];
        for (int i = 0; i < 6; i++)
            index[i] = (byte)(fileTime >> (56 - 8 * i));
        conversation.ToByteArray().CopyTo(index, 6);
        return index;
    }

    /// <summary>
    /// Derives a conversation id from a text that all messages of the conversation share, such as the
    /// Message-ID of its first message, so messages that carry no index still end up together.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.SuppressMessage("Security", "CA5351",
        Justification = "Not cryptographic: the hash only turns a text into a GUID, which must stay the same across versions.")]
    public static Guid IdFromText(string text) => new Guid(MD5.HashData(Encoding.UTF8.GetBytes(text ?? string.Empty)));
}

/// <summary>The role of a folder that Outlook treats specially.</summary>
public enum SpecialFolder
{
    /// <summary>The folder mail is delivered to.</summary>
    Inbox,
    /// <summary>Mail waiting to be sent.</summary>
    Outbox,
    /// <summary>Mail that has been sent.</summary>
    SentItems,
    /// <summary>Deleted items. A store always has one; naming a folder replaces the built-in one.</summary>
    DeletedItems,
    /// <summary>Mail being written.</summary>
    Drafts,
    /// <summary>The default calendar.</summary>
    Calendar,
    /// <summary>The default contacts folder.</summary>
    Contacts,
    /// <summary>The default task list.</summary>
    Tasks,
    /// <summary>The default notes folder.</summary>
    Notes,
    /// <summary>The journal.</summary>
    Journal,
}
