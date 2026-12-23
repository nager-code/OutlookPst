using System;
using System.Collections.Generic;
using System.IO;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>
/// The files of the parts of an export: "name.ext", "name-002.ext", "name-003.ext" and so on. Says what they are called,
/// opens them, and finds those an earlier run finished.
/// </summary>
/// <param name="path">The file of the first part.</param>
internal sealed class PartFiles(string path)
{
    private readonly string _path = path;

    /// <summary>The file of the N-th part: the first is the given path; later parts get a "-NNN" suffix.</summary>
    public string NameOf(int index)
    {
        if (index <= 1) return _path;
        string dir = Path.GetDirectoryName(_path) ?? string.Empty;
        string name = Path.GetFileNameWithoutExtension(_path);
        string ext = Path.GetExtension(_path);
        return Path.Combine(dir, $"{name}-{index:D3}{ext}");
    }

    /// <summary>Makes the file of the N-th part anew.</summary>
    /// <remarks>
    /// It refuses to follow a symbolic link planted at the part's (predictable) name, so a local attacker who can write
    /// the output directory cannot have the export truncate a file elsewhere; a regular file at the path is overwritten
    /// as before, and a crashed part is rewritten on resume.
    /// </remarks>
    public PstOutputStream Open(int index)
    {
        string file = NameOf(index);
        RefuseSymlink(file);
        return new PstOutputStream(new FileStream(file, FileMode.Create, FileAccess.ReadWrite));
    }

    /// <summary>Opens the file of the N-th part of a copy, which may be the source of the copy under another name.</summary>
    /// <remarks>
    /// It is opened without being cut, and only for this export. The source is open for reading while the copy is
    /// written, so if the part is the source under another name, the source holds it against this and the open fails
    /// before anything is written (on Linux and macOS through the advisory lock .NET takes for FileShare). The part is
    /// cut to nothing only once it is this export's.
    /// </remarks>
    public PstOutputStream OpenForCopy(int index)
    {
        string path = NameOf(index);
        RefuseSymlink(path);
        var file = new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        try
        {
            file.SetLength(0);
            return new PstOutputStream(file);
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    // Throws when `file` is a symbolic link, whether or not its target exists. It is not a link, or does not
    // exist, when ResolveLinkTarget returns null or throws that it is missing.
    private static void RefuseSymlink(string file)
    {
        bool isLink;
        try { isLink = File.ResolveLinkTarget(file, returnFinalTarget: false) != null; }
        catch (IOException) { isLink = false; }
        if (isLink)
            throw new IOException(
                $"Refusing to write to '{file}': it is a symbolic link. Remove it or export to another path.");
    }

    /// <summary>The parts on disk from the first up to the first that is missing or was not finished.</summary>
    public List<(int Index, string Name)> ScanFinished()
    {
        var parts = new List<(int Index, string Name)>();
        for (int i = 1; ; i++)
        {
            string file = NameOf(i);
            if (IsCompletePst(file)) parts.Add((i, Path.GetFileName(file)));
            else if (!File.Exists(file) && File.Exists(file + ".zip")) parts.Add((i, Path.GetFileName(file) + ".zip"));
            else return parts;
        }
    }

    // True only for a fully finalized PST: the header magic ("!BDN") is written at finalization, so a
    // partial file left by a crash reads as incomplete.
    private static bool IsCompletePst(string file)
    {
        // A file being written next to an archive of the same name means the archive is older: PstPartCompressor
        // deletes the file only after the archive is whole, and a file is written anew only for a part not finished.
        if (!File.Exists(file)) return false;
        try
        {
            using (var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                var magic = new byte[4];
                return fs.Read(magic, 0, 4) == 4
                    && magic[0] == 0x21 && magic[1] == 0x42 && magic[2] == 0x44 && magic[3] == 0x4E; // "!BDN"
            }
        }
        catch { return false; }
    }

    /// <summary>True when two paths name the same file: as they are, or with the symbolic links on the way followed.</summary>
    public static bool SamePath(string a, string b)
    {
        var comparison = OperatingSystem.IsLinux() ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), comparison)
            || string.Equals(WithLinksFollowed(a), WithLinksFollowed(b), comparison);
    }

    // The full path with every symbolic link on it followed, for the part of the path that exists.
    private static string WithLinksFollowed(string path)
    {
        string full = Path.GetFullPath(path);
        // The target of a link can have links on its way again; a loop of links is cut after a few rounds.
        for (int round = 0; round < 8; round++)
        {
            string root = Path.GetPathRoot(full) ?? string.Empty;
            string resolved = root;
            bool followed = false;
            foreach (string name in full[root.Length..].Split(
                         [Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries))
            {
                string next = Path.Combine(resolved, name);
                FileSystemInfo? target = null;
                try
                {
                    target = File.ResolveLinkTarget(next, returnFinalTarget: true);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    // Not there, not readable, or a loop: taken as it is written.
                }
                if (target != null)
                {
                    resolved = Path.GetFullPath(target.FullName);
                    followed = true;
                }
                else
                {
                    resolved = next;
                }
            }
            if (!followed) return resolved;
            full = resolved;
        }
        return full;
    }

    /// <summary>
    /// Removes the file of a part that was not finished: it has no header and no B-trees, so it is no PST, only a file
    /// that looks like one.
    /// </summary>
    public static void DeleteUnfinished(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
        {
            // It cannot be removed; what stopped the export is what the caller has to hear about.
        }
    }
}
