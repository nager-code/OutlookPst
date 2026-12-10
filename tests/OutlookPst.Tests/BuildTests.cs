using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;
using OutlookPst.Eml;
using OutlookPst.Pim;

namespace OutlookPst.Tests;

/// <summary>What the build puts into the DLLs that are packed.</summary>
public sealed class BuildTests
{
    public static TheoryData<string> Libraries => new()
    {
        typeof(Pst).Assembly.Location,
        typeof(EmlMapper).Assembly.Location,
        typeof(IcalMapper).Assembly.Location,
    };

    [Theory]
    [MemberData(nameof(Libraries))]
    public void The_libraries_carry_their_symbols_and_in_CI_no_path_of_the_build_machine(string path)
    {
        using var pe = new PEReader(File.OpenRead(path));
        var embedded = pe.ReadDebugDirectory().Where(e => e.Type == DebugDirectoryEntryType.EmbeddedPortablePdb).ToList();
        var entry = Assert.Single(embedded);

        using var provider = pe.ReadEmbeddedPortablePdbDebugDirectoryData(entry);
        var pdb = provider.GetMetadataReader();
        var documents = pdb.Documents.Select(d => pdb.GetString(pdb.GetDocument(d).Name)).ToList();
        Assert.Contains(documents, d => d.EndsWith(".cs", StringComparison.Ordinal));

        // A CI build maps the paths of the sources to /_/, so that a commit builds the same DLLs wherever it is checked out.
        if (Environment.GetEnvironmentVariable("CI") == "true")
            Assert.All(documents, d => Assert.StartsWith("/_/", d, StringComparison.Ordinal));
    }
}
