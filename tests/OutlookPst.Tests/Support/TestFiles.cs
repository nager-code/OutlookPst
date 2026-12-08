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
