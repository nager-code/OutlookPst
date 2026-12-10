using System;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst;

/// <summary>
/// A PST or OST file opened for reading. It gives the message store with its folders and messages
/// (<see cref="Store"/>), and below them the nodes of the file (<see cref="Nodes"/>), their property and table
/// contexts, and the names of the named properties. Nothing is changed in the file.
/// </summary>
/// <remarks>
/// <para>The file is read on demand: opening it reads the header only, and every look-up reads the pages and blocks
/// it needs. Other programs may keep writing the file while it is open; what they write after it was opened may not
/// be seen.</para>
/// <para>An instance and what is read from it may be used from several threads at once.</para>
/// <para>A file that is damaged, or was prepared to do harm, makes the reader throw a <see cref="PstFormatException"/>
/// at the structure that failed its checks; a value larger than <see cref="PstReadOptions.MaxValueLength"/> a
/// <see cref="PstValueTooLargeException"/>. Both are <see cref="IOException"/>s.</para>
/// </remarks>
/// <example>
/// <code>
/// using var pst = PstFile.Open("archive.pst");
/// var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox);
/// foreach (var summary in inbox?.EnumerateMessages() ?? [])
///     Console.WriteLine($"{summary.Subject}: {summary.Open().GetBodyText()}");
/// </code>
/// </example>
public sealed class PstFile : IDisposable
{
    private readonly PstSource _source;
    // The named property map, or how reading it failed.
    private object? _namedProperties;
    private PstStore? _store;

    private PstFile(PstSource source, PstReadOptions options)
    {
        _source = source;
        try
        {
            Nodes = new NdbReader(source, options);
        }
        catch
        {
            source.Dispose();
            throw;
        }
    }

    /// <summary>Opens the file at <paramref name="path"/> for reading.</summary>
    /// <remarks>
    /// The file is opened so that another process may still open, change or delete it. The reader holds no fixed
    /// copy, so a change another process makes with valid checksums can become visible between reads, block by
    /// block; a sequence that reads the same place twice may see two different values. For a view that cannot change
    /// under the reader, use <see cref="OutlookPst.Inspection.PstReport.Create(string, OutlookPst.Inspection.PstReportOptions)"/> (it opens with
    /// <see cref="System.IO.FileShare.Read"/>) or read from a copy or an in-memory stream.
    /// </remarks>
    /// <exception cref="PstFormatException">The file is not a PST or OST file, or its header is damaged.</exception>
    public static PstFile Open(string path, PstReadOptions? options = null)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        return new PstFile(PstSource.OpenFile(path), options ?? PstReadOptions.Default);
    }

    // Opens the file at a path and lets other processes only do what `share` allows while it is open. FileShare.Read
    // keeps the bytes from changing under the reader, for a report whose result (and hash) must match one file.
    internal static PstFile Open(string path, System.IO.FileShare share, PstReadOptions? options = null)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        return new PstFile(PstSource.OpenFile(path, share), options ?? PstReadOptions.Default);
    }

    /// <summary>
    /// Reads a file from a readable, seekable stream. The stream is disposed with the file unless
    /// <paramref name="leaveOpen"/> is true; reads from several threads take turns on it.
    /// </summary>
    /// <remarks>
    /// The reader holds no fixed copy of the stream's bytes: if something else changes them while the file is open,
    /// a later read can see the change, block by block, so two reads of the same place may differ. Pass a stream
    /// nothing else writes (for instance a <see cref="System.IO.MemoryStream"/> over a snapshot) for a stable view.
    /// </remarks>
    /// <exception cref="PstFormatException">The data is not a PST or OST file, or its header is damaged.</exception>
    public static PstFile Open(Stream stream, bool leaveOpen = false, PstReadOptions? options = null) =>
        new PstFile(PstSource.FromStream(stream, leaveOpen), options ?? PstReadOptions.Default);

    // Reads a file through a handle that is also written through, by a change of the file in place. The handle stays
    // open when the file is disposed.
    internal static PstFile Open(Microsoft.Win32.SafeHandles.SafeFileHandle handle, string path, PstReadOptions? options = null) =>
        new PstFile(PstSource.FromHandle(handle, path), options ?? PstReadOptions.Default);

    /// <summary>The full path of the file, or null when it was read from a stream.</summary>
    internal string? FilePath => _source.FilePath;

    /// <summary>The node database: nodes, blocks and their data.</summary>
    public NdbReader Nodes { get; }

    /// <summary>The header of the file.</summary>
    internal PstHeader Header => Nodes.Header;

    /// <summary>The variant of the format.</summary>
    public PstFormat Format => Nodes.Format;

    /// <summary>How the data blocks of the file are encoded.</summary>
    public BlockEncoding Encoding => Nodes.Encoding;

    /// <summary>True for an OST file, false for a PST file.</summary>
    public bool IsOst => Nodes.Header.IsOst;

    /// <summary>
    /// The names of the named properties of the file: what the property IDs from 0x8000 on stand for. Read once,
    /// when first asked for; a map that is damaged is reported, as the same exception, each time it is asked for.
    /// </summary>
    /// <exception cref="PstFormatException">The map is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">A stream of the map is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public NamedPropertyMap NamedProperties
    {
        get
        {
            var state = Volatile.Read(ref _namedProperties);
            if (state == null)
            {
                // A damaged map is not read again: its three streams can each be as large as MaxValueLength, and the
                // map is asked for by every message whose named properties are read.
                try
                {
                    state = Nodes.TryGetNode(Nid.NameToIdMap, out var node)
                        ? NamedPropertyMap.Read(PropertyContext.Read(node))
                        : NamedPropertyMap.Empty;
                }
                catch (Exception ex) when (ex is PstFormatException or PstValueTooLargeException)
                {
                    state = ExceptionDispatchInfo.Capture(ex);
                }
                state = Interlocked.CompareExchange(ref _namedProperties, state, null) ?? state;
            }
            if (state is ExceptionDispatchInfo failure) failure.Throw();
            return (NamedPropertyMap)state;
        }
    }

    /// <summary>
    /// The message store: its folders and the messages in them. Read once, when first asked for.
    /// </summary>
    /// <exception cref="PstFormatException">The file has no message store, or it is damaged.</exception>
    public PstStore Store => ValueReader.Once(ref _store, this, static file => file.ReadStore());

    /// <summary>Gets a node by its ID.</summary>
    /// <exception cref="System.Collections.Generic.KeyNotFoundException">The file has no such node.</exception>
    public Node GetNode(Nid nid) => Nodes.GetNode(nid);

    /// <summary>Reads the property context of a node: the properties of a store, folder, message or attachment.</summary>
    public PropertyContext ReadPropertyContext(Nid nid) => PropertyContext.Read(Nodes.GetNode(nid));

    /// <summary>Reads the table context of a node: the rows of a hierarchy, contents or associated contents table.</summary>
    public TableContext ReadTableContext(Nid nid) => TableContext.Read(Nodes.GetNode(nid));

    private PstStore ReadStore() => Nodes.TryGetNode(Nid.MessageStore, out var node)
        ? new PstStore(this, PropertyContext.Read(node))
        : throw new PstFormatException("The file is damaged: it has no message store.");

    /// <summary>
    /// Makes a report on the file: what its header says, what it is made of, what it holds and what is out of order
    /// in it. See <see cref="Inspection.PstReport"/> for what the report can and cannot say; to report all of a damaged
    /// file, use <see cref="Inspection.PstReport.Create(string,Inspection.PstReportOptions)"/>.
    /// </summary>
    public Inspection.PstReport CreateReport(Inspection.PstReportOptions? options = null) => Inspection.PstReport.Create(this, options);

    /// <summary>Closes the file.</summary>
    public void Dispose() => _source.Dispose();
}
