using System.Text.RegularExpressions;

namespace OutlookPst.Tests;

/// <summary>The examples of the README are those in <see cref="ReadmeSamples"/>, which the build compiles.</summary>
public sealed partial class ReadmeTests
{
    [Fact]
    public void Every_example_of_the_README_is_compiled_as_it_stands()
    {
        string readme = Resource("README.md");
        // The samples are indented by two levels, and take the using directives of all examples at their top.
        string samples = string.Join('\n', Resource("ReadmeSamples.cs").Split('\n')
            .Select(line => line.TrimEnd('\r'))
            .Select(line => line.StartsWith("        ", StringComparison.Ordinal) ? line[8..] : line));

        var examples = CSharpBlock().Matches(readme).Select(m => m.Groups[1].Value).ToList();
        Assert.NotEmpty(examples);
        foreach (string example in examples)
        {
            string code = string.Join('\n', example.Split('\n')
                .Select(line => line.TrimEnd('\r'))
                .Where(line => !UsingDirective().IsMatch(line))).Trim('\n');
            Assert.True(samples.Contains(code, StringComparison.Ordinal),
                "This example of the README is not in ReadmeSamples.cs, so nothing compiles it:\n" + code);
        }
    }

    [Fact]
    public void Every_link_of_the_README_leads_somewhere_from_the_package_as_well()
    {
        // The README is also the page of the NuGet packages, where a link relative to the repository leads nowhere.
        string text = CodeBlock().Replace(Resource("README.md"), string.Empty);
        var targets = InlineLink().Matches(text).Select(m => m.Groups[1].Value)
            .Concat(LinkDefinition().Matches(text).Select(m => m.Groups[1].Value)).ToList();
        Assert.NotEmpty(targets);
        Assert.All(targets, target => Assert.True(target.StartsWith("https://", StringComparison.Ordinal) || target.StartsWith('#'),
            $"The link to {target} works only in the repository."));
    }

    private static string Resource(string name)
    {
        using var stream = typeof(ReadmeTests).Assembly.GetManifestResourceStream(name)
            ?? throw new InvalidOperationException($"The test assembly does not carry {name}.");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd().Replace("\r\n", "\n", StringComparison.Ordinal);
    }

    [GeneratedRegex(@"```csharp\n(.*?)```", RegexOptions.Singleline)]
    private static partial Regex CSharpBlock();

    [GeneratedRegex(@"^using\s+[\w.]+;\s*$")]
    private static partial Regex UsingDirective();

    [GeneratedRegex(@"```.*?```", RegexOptions.Singleline)]
    private static partial Regex CodeBlock();

    [GeneratedRegex(@"\]\(([^)\s]+)\)")]
    private static partial Regex InlineLink();

    [GeneratedRegex(@"^\[[^\]]+\]:\s*(\S+)", RegexOptions.Multiline)]
    private static partial Regex LinkDefinition();
}
