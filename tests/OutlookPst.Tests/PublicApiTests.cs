namespace OutlookPst.Tests;

/// <summary>
/// What callers can reach. The full list is in <c>src/*/PublicAPI.*.txt</c>, which the build checks; this test keeps
/// the writing side of the format from coming back into it.
/// </summary>
public sealed class PublicApiTests
{
    [Fact]
    public void The_writing_side_of_the_format_and_its_raw_structures_are_not_public()
    {
        string[] inside =
        [
            "NdbWriter", "NdbUpdater", "NodeCopier", "BTreeBuilder", "BTreePageSerializer", "DataTreeBuilder",
            "SubnodeBlockBuilder", "AllocationMapBuilder", "HeaderWriter", "BlockSerializer", "PstOutputStream",
            "HeapOnNodeBuilder", "BthBuilder", "PropertyContextBuilder", "TableContextBuilder", "StoreWriter",
            "PstHeader", "Block", "HeapOnNode", "BTreeOnHeap", "CompressedRtf", "RtfEncapsulation",
        ];
        var assembly = typeof(PstFile).Assembly;
        var all = assembly.GetTypes().Select(t => t.Name).ToHashSet();
        Assert.All(inside, name => Assert.Contains(name, all)); // the names are those of the types
        var exported = assembly.GetExportedTypes().Select(t => t.Name).ToHashSet();
        Assert.All(inside, name => Assert.DoesNotContain(name, exported));
    }
}
