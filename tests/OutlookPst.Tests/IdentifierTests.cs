using System.Text;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>The values that tie items together: the global object id of a meeting and the search key of an address.</summary>
public sealed class IdentifierTests
{
    [Fact]
    public void Uids_that_differ_outside_ASCII_give_different_ids()
    {
        byte[] a = GlobalObjectId.FromUid("Termin-ä@example.com"), b = GlobalObjectId.FromUid("Termin-ö@example.com");

        Assert.NotEqual(a, b);
        Assert.Equal(GlobalObjectId.FromUid("Termin-ä@example.com"), a); // and the same UID the same id
        byte[] uid = Encoding.UTF8.GetBytes("Termin-ä@example.com");
        Assert.True(a.AsSpan(a.Length - uid.Length - 1, uid.Length).SequenceEqual(uid));
    }

    [Fact]
    public void Addresses_that_differ_outside_ASCII_get_different_search_keys()
    {
        Assert.NotEqual(EntryId.SearchKey("SMTP", "jörg@example.com"), EntryId.SearchKey("SMTP", "jürg@example.com"));
        Assert.Equal(Encoding.ASCII.GetBytes("SMTP:BOB@EXAMPLE.COM\0"), EntryId.SearchKey("SMTP", "bob@example.com"));
    }
}
