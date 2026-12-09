using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>
/// The values that tie items together: the global object id of a meeting, the search key of an address and the fixed
/// NIDs of a store.
/// </summary>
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

    /// <summary>The fixed NIDs have the values of MS-PST 2.4.1, 2.4.5.3.1 and 2.4.6.1.1, written out here.</summary>
    [Fact]
    public void The_fixed_nids_have_the_values_of_the_specification()
    {
        Assert.Equal(0x21u, Nid.MessageStore.Value);
        Assert.Equal(0x61u, Nid.NameToIdMap.Value);
        Assert.Equal(0xA1u, Nid.NormalFolderTemplate.Value);
        Assert.Equal(0xC1u, Nid.SearchFolderTemplate.Value);
        Assert.Equal(0x122u, Nid.RootFolder.Value);
        Assert.Equal(0x1E1u, Nid.SearchManagementQueue.Value);
        Assert.Equal(0x201u, Nid.SearchActivityList.Value);
        Assert.Equal(0x261u, Nid.SearchDomain.Value);
        Assert.Equal(0x671u, Nid.AttachmentTable.Value);
        Assert.Equal(0x692u, Nid.RecipientTable.Value);
    }
}
