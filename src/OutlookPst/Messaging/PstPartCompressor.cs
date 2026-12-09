using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookPst.Messaging;

/// <summary>
/// Compresses a finalized PST part into a sibling <c>.zip</c> and removes the raw file, off the
/// writer's thread. The raw file is only deleted after the archive is fully written and moved into
/// place under its final name, so a crash mid-compression never leaves neither artifact behind.
/// </summary>
internal static class PstPartCompressor
{
    /// <summary>
    /// Compresses <paramref name="pstPath"/> into <c>{pstPath}.zip</c> and deletes the source, holding
    /// <paramref name="gate"/> for the duration so only one compression runs at a time.
    /// </summary>
    public static async Task CompressAndReplaceAsync(string pstPath, SemaphoreSlim gate)
    {
        await gate.WaitAsync().ConfigureAwait(false);
        string zipPath = pstPath + ".zip";
        // A random, unguessable temporary name created only if new (CreateNew): a symbolic link planted at a
        // predictable "{zip}.tmp" can no longer have the archive written through it onto a file elsewhere.
        string tempZipPath = zipPath + "." + System.Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var zipStream = new FileStream(tempZipPath, new FileStreamOptions { Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None }))
            using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Create))
            {
                var entry = archive.CreateEntry(Path.GetFileName(pstPath), CompressionLevel.Optimal);
                using (var entryStream = entry.Open())
                using (var source = new FileStream(pstPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                    await source.CopyToAsync(entryStream).ConfigureAwait(false);
            }
            if (File.Exists(zipPath)) File.Delete(zipPath);
            File.Move(tempZipPath, zipPath);
            File.Delete(pstPath);
        }
        catch
        {
            try { if (File.Exists(tempZipPath)) File.Delete(tempZipPath); } catch { /* best-effort cleanup */ }
            throw;
        }
        finally
        {
            gate.Release();
        }
    }
}
