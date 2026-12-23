using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookPst.Messaging;

/// <summary>
/// Where a resumable export remembers between runs which parts it finished and which roles its folders have (see
/// <see cref="PstExportSession.Resume"/>). The parts are those of this run and of the runs it continues: the file names
/// them, so parts an earlier export left at the same place are never taken for parts of this one.
/// </summary>
/// <remarks>
/// A first line says what the file is; then there is a line per finished part ("part", its number, the name of its file)
/// and per role ("role", the kind, the folder path in Base64). It is written to a file beside it and moved over it, so a
/// crash leaves the one before or the one after. It is used by one thread at a time, the one that writes the export.
/// </remarks>
internal sealed class ExportManifest
{
    private const string Header = "OutlookPst resumable export 1";

    private readonly string _file;
    private readonly List<(int Index, string Name)> _parts;
    private readonly List<(string Path, SpecialFolder Kind)> _roles;

    private ExportManifest(string path, List<(int Index, string Name)> parts, List<(string Path, SpecialFolder Kind)> roles)
    {
        _file = FileOf(path);
        _parts = parts;
        _roles = roles;
    }

    /// <summary>
    /// The manifest of an export with its first part at <paramref name="path"/> that knows of no roles yet, and has
    /// finished <paramref name="parts"/>.
    /// </summary>
    public ExportManifest(string path, params IEnumerable<(int Index, string Name)> parts)
        : this(path, [.. parts], [])
    {
    }

    /// <summary>
    /// The manifest an export with its first part at <paramref name="path"/> left; null where there is none, or the
    /// file is not one.
    /// </summary>
    public static ExportManifest? Read(string path)
    {
        string file = FileOf(path);
        if (!File.Exists(file)) return null;
        var lines = File.ReadAllLines(file);
        if (lines.Length == 0 || lines[0] != Header) return null;
        var parts = new List<(int Index, string Name)>();
        var roles = new List<(string Path, SpecialFolder Kind)>();
        foreach (var line in lines.Skip(1))
        {
            var fields = line.Split('\t');
            if (fields.Length != 3) continue;
            if (fields[0] == "part" && int.TryParse(fields[1], NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index > 0)
            {
                parts.Add((index, fields[2]));
            }
            else if (fields[0] == "role" && Enum.TryParse<SpecialFolder>(fields[1], out var kind))
            {
                try { roles.Add((Encoding.UTF8.GetString(Convert.FromBase64String(fields[2])), kind)); }
                catch (FormatException) { /* a line that is not ours is left alone */ }
            }
        }
        return new ExportManifest(path, parts, roles);
    }

    private static string FileOf(string path) => path + ".resume";

    /// <summary>The parts that are finished: their numbers and the names of their files.</summary>
    public IReadOnlyList<(int Index, string Name)> Parts => _parts;

    /// <summary>The roles of the folders, by their paths.</summary>
    public IReadOnlyList<(string Path, SpecialFolder Kind)> Roles => _roles;

    /// <summary>Notes a part that is finished.</summary>
    public void AddPart(int index, string name)
    {
        _parts.Add((index, name));
        Save();
    }

    /// <summary>Notes the folder that has a role; it had none before, or another folder had it.</summary>
    public void SetRole(string path, SpecialFolder kind)
    {
        _roles.RemoveAll(r => r.Kind == kind);
        _roles.Add((path, kind));
        Save();
    }

    /// <summary>Writes the file.</summary>
    public void Save()
    {
        var lines = new List<string> { Header };
        foreach (var (index, name) in _parts)
            lines.Add(FormattableString.Invariant($"part\t{index}\t{name}"));
        foreach (var (path, kind) in _roles)
            lines.Add("role\t" + kind + "\t" + Convert.ToBase64String(Encoding.UTF8.GetBytes(path)));
        // A fresh, unpredictably named temporary (owner-only on Unix), then an atomic move over the
        // manifest: a symbolic link planted at a guessable "{file}.tmp" can no longer have the write follow
        // it, and the move replaces the manifest itself without following a link planted there.
        string temporary = WriteToFreshTemp(_file, lines);
        try { File.Move(temporary, _file, overwrite: true); }
        catch { try { File.Delete(temporary); } catch (IOException) { } throw; }
    }

    /// <summary>Removes the file: the export is complete, and nothing is left to resume.</summary>
    public void Delete()
    {
        if (File.Exists(_file)) File.Delete(_file);
    }

    // Writes the lines to a fresh file next to `finalPath`, named with a random part so it cannot be guessed and
    // pre-empted by a symbolic link, created only if new (CreateNew) and, on Unix, readable only by its owner.
    private static string WriteToFreshTemp(string finalPath, List<string> lines)
    {
        string dir = Path.GetDirectoryName(finalPath) ?? string.Empty;
        string prefix = Path.GetFileName(finalPath);
        while (true)
        {
            string temp = Path.Combine(dir, prefix + "." + Guid.NewGuid().ToString("N") + ".tmp");
            var options = new FileStreamOptions { Mode = FileMode.CreateNew, Access = FileAccess.Write, Share = FileShare.None };
            if (!OperatingSystem.IsWindows())
                options.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
            FileStream stream;
            try { stream = new FileStream(temp, options); }
            catch (IOException) when (File.Exists(temp)) { continue; } // a name clash, vanishingly unlikely
            using (stream)
            using (var writer = new StreamWriter(stream, new UTF8Encoding(false)))
                foreach (string line in lines) writer.WriteLine(line);
            return temp;
        }
    }
}
