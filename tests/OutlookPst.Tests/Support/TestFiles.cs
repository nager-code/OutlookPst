using System.Security.Cryptography;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Real PST and OST files the tests read. They are not part of the repository: each is downloaded once into
/// <c>.testdata</c> at the root of the repository (or the folder <c>OUTLOOKPST_TESTDATA</c> names) and checked against
/// its SHA-256 before use. With <c>OUTLOOKPST_SKIP_DOWNLOADS=1</c> a test whose file is missing is skipped instead of
/// downloading it.
/// </summary>
internal static class TestFiles
{
    private const string EnronBase = "https://huggingface.co/datasets/intellekthq/enron-ferc-pst/resolve/main/data/";
    private const string JavaLibpstBase = "https://raw.githubusercontent.com/rjohnsondev/java-libpst/develop/src/test/resources/";

    // Named by commit, so a file that moves in its repository is still found.
    private const string PstsdkBase = "https://raw.githubusercontent.com/enrondata/pstsdk/70701d755f52412f0f21ed216968e314433a324e/sourceCode/fairport/trunk/test/";
    private const string TikaBase = "https://raw.githubusercontent.com/apache/tika/94570fce6e541df5d830761cb584540d4612498c/tika-parsers/tika-parsers-standard/" +
        "tika-parsers-standard-modules/tika-parser-microsoft-module/src/test/resources/test-documents/";

    /// <summary>The names <see cref="Small"/> knows: small files written by Outlook that other projects test with.</summary>
    public static readonly string[] SmallNames = ["ansi-mail", "ansi-post", "attached-message", "password", "tika-mails", "body-types"];

    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(10) };
    private static readonly SemaphoreSlim DownloadLock = new(1, 1);

    /// <summary>A small mailbox of the Enron corpus: 250 mails in 18 folders, Unicode, compressible encoding.</summary>
    public static Task<string> EnronSouth() =>
        Get("enron/zl_south-s_000.pst", EnronBase + "zl_south-s_000.pst",
            "852f2090a3a44df3294baab6d6a432cbeecf6bfa2c92944e8c89ffcca14104ab");

    /// <summary>610 mails of the Enron corpus.</summary>
    public static Task<string> EnronHarris() =>
        Get("enron/zl_harris-s_000.pst", EnronBase + "zl_harris-s_000.pst",
            "16464d9be227bf78dc24b1bb48c5ed1f066c257f279a2acb57b4b9e5cbc89128");

    /// <summary>766 mails of the Enron corpus.</summary>
    public static Task<string> EnronPereira() =>
        Get("enron/zl_pereira-s_000.pst", EnronBase + "zl_pereira-s_000.pst",
            "875c5f24c6b83604025d2ff2fb2e3c7c906efa01e394dc987ebb24a21b853b51");

    /// <summary>The mailbox of Kenneth Lay: 357 MB, 14,753 mails, many with attachments.</summary>
    public static Task<string> EnronLay() =>
        Get("enron/zl_lay-k_000.pst", EnronBase + "zl_lay-k_000.pst",
            "ef796bd11070ec6b4ca2a10a85d1038e476a19c20e24550e2bd7b6a3efc4430e");

    /// <summary>A PST written by Outlook with a contact group, contacts and a calendar (java-libpst test file).</summary>
    public static Task<string> DistributionList() =>
        Get("samples/jl_dist-list.pst", JavaLibpstBase + "dist-list.pst",
            "c86841da106036b5abe5a2141dc7644cbb2bf8b504873515eb35a2efeb8c28ac");

    /// <summary>An OST of Outlook 2013 with 4 KB pages and compressed blocks (java-libpst test file).</summary>
    public static Task<string> Ost2013() =>
        Get("samples/jl_example-2013.ost", JavaLibpstBase + "example-2013.ost",
            "b18ff390d0c22273029ee580ab6025976af69a4f84e276d1b1c01a988650853d");

    /// <summary>A PST in the old ANSI format with one mail and one attachment (PST File Format SDK test file).</summary>
    public static Task<string> AnsiMail() =>
        Get("samples/pstsdk_sample2.pst", PstsdkBase + "sample2.pst",
            "587a1ae2785eb218d7d42a98d43ded546aa72670908269d7b3ab25a711a91871");

    /// <summary>A PST in the old ANSI format with a post and a password (PST File Format SDK test file).</summary>
    public static Task<string> AnsiPost() =>
        Get("samples/pstsdk_test_ansi.pst", PstsdkBase + "test_ansi.pst",
            "f1ff591b7441f8fcf78cc6c65a78c5d168763338f2fcdf3df5745e742bd66d04");

    /// <summary>A PST with a mail that has a message attached (PST File Format SDK test file).</summary>
    public static Task<string> AttachedMessage() =>
        Get("samples/pstsdk_submessage.pst", PstsdkBase + "submessage.pst",
            "b619c5c7746e119fbdc6056d0acd70dc3d900a6fba2875570283aec7c3ef73e1");

    /// <summary>A PST with a password, a contact and a contact group (java-libpst test file).</summary>
    public static Task<string> PasswordProtected() =>
        Get("samples/jl_passworded.pst", JavaLibpstBase + "passworded.pst",
            "e1085e210bc823fcfbdd1220da08b51423f3c39301c563a99dde71895f2af217");

    /// <summary>A PST with seven mails, one of them with a message attached (Apache Tika test file).</summary>
    public static Task<string> TikaMails() =>
        Get("samples/tika_testPST.pst", TikaBase + "testPST.pst",
            "f2a6b1d2cad00f574e3d1c1211c4b1c854d6526caea77213adc3da92b7813ae3");

    /// <summary>A PST with the same mail as HTML, as rich text and as plain text (Apache Tika test file).</summary>
    public static Task<string> BodyTypes() =>
        Get("samples/tika_testPST_variousBodyTypes.pst", TikaBase + "testPST_variousBodyTypes.pst",
            "24c5e6bbb8bf26a817c977283e40e7b69d2661fec0845abbe177f97efcb05fb0");

    /// <summary>One of the small files, by one of the <see cref="SmallNames"/>.</summary>
    public static Task<string> Small(string name) => name switch
    {
        "ansi-mail" => AnsiMail(),
        "ansi-post" => AnsiPost(),
        "attached-message" => AttachedMessage(),
        "password" => PasswordProtected(),
        "tika-mails" => TikaMails(),
        "body-types" => BodyTypes(),
        _ => throw new ArgumentOutOfRangeException(nameof(name)),
    };

    private static async Task<string> Get(string name, string url, string sha256)
    {
        string path = Path.Combine(Root(), name);
        if (File.Exists(path))
            return path;
        if (Environment.GetEnvironmentVariable("OUTLOOKPST_SKIP_DOWNLOADS") == "1")
            Assert.Skip($"{name} is not downloaded and OUTLOOKPST_SKIP_DOWNLOADS is set.");

        await DownloadLock.WaitAsync(TestContext.Current.CancellationToken);
        try
        {
            if (File.Exists(path))
                return path;
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            string partial = path + ".download";
            using (var response = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, TestContext.Current.CancellationToken))
            {
                response.EnsureSuccessStatusCode();
                await using var body = await response.Content.ReadAsStreamAsync(TestContext.Current.CancellationToken);
                await using var file = File.Create(partial);
                await body.CopyToAsync(file, TestContext.Current.CancellationToken);
            }

            string actual;
            await using (var file = File.OpenRead(partial))
                actual = Convert.ToHexStringLower(await SHA256.HashDataAsync(file, TestContext.Current.CancellationToken));
            if (actual != sha256)
            {
                File.Delete(partial);
                Assert.Fail($"{url} has the SHA-256 {actual}, not {sha256}.");
            }
            File.Move(partial, path, overwrite: true);
            return path;
        }
        finally
        {
            DownloadLock.Release();
        }
    }

    private static string Root()
    {
        string? configured = Environment.GetEnvironmentVariable("OUTLOOKPST_TESTDATA");
        if (!string.IsNullOrEmpty(configured))
            return configured;
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir != null; dir = dir.Parent)
        {
            if (File.Exists(Path.Combine(dir.FullName, "OutlookPst.slnx")))
                return Path.Combine(dir.FullName, ".testdata");
        }
        return Path.Combine(Path.GetTempPath(), "outlookpst-testdata");
    }
}
