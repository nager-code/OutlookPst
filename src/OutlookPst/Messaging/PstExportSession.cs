using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>One output file produced by an export (a "part" when splitting is enabled).</summary>
public sealed class PstPart
{
    /// <summary>The file name/identifier of this part.</summary>
    public string Name { get; }
    /// <summary>The size of the PST of this part in bytes, before it is compressed.</summary>
    public long Length => (long)Header.IbFileEof;
    // The header the part was completed with.
    internal PstHeader Header { get; }
    /// <summary>
    /// Completes when the file of this part is final: at once, or when its background compression has finished.
    /// Already-completed when compression is off (the part is durable the moment it's returned).
    /// </summary>
    public Task WhenReady { get; }
    internal PstPart(string name, PstHeader header, Task whenReady) { Name = name; Header = header; WhenReady = whenReady; }
}

/// <summary>An item that could not be written and was left out of the export.</summary>
public sealed class ExportItemError
{
    /// <summary>The folder the item was meant for.</summary>
    public string FolderPath { get; }
    /// <summary>The subject of the item.</summary>
    public string Subject { get; }
    /// <summary>The message class of the item, e.g. IPM.Note.</summary>
    public string MessageClass { get; }
    /// <summary>What went wrong.</summary>
    public Exception Error { get; }
    /// <summary>The <see cref="MessageItem.Tag"/> of the item; null when it had none.</summary>
    public object? Tag { get; }
    internal ExportItemError(string folderPath, string subject, string messageClass, Exception error, object? tag)
    {
        FolderPath = folderPath; Subject = subject; MessageClass = messageClass; Error = error; Tag = tag;
    }
}

/// <summary>The result of a completed export: one part per PST file written.</summary>
public sealed class PstExportResult
{
    /// <summary>All PST files written, in order.</summary>
    public IReadOnlyList<PstPart> Parts { get; }
    /// <summary>The items that could not be written and were left out.</summary>
    public IReadOnlyList<ExportItemError> Failures { get; }
    internal PstExportResult(IReadOnlyList<PstPart> parts, IReadOnlyList<ExportItemError> failures) { Parts = parts; Failures = failures; }
}

/// <summary>
/// High-level entry point for exporting a mailbox to a PST when items are <em>pushed</em> by a caller
/// (e.g. a backup application reading from its own store), rather than scanned from disk.
///
/// <para><b>Threading contract.</b> The <c>Add*</c> methods are safe to call concurrently from many
/// threads — items go on a bounded queue (backpressure throttles producers and keeps memory bounded).
/// A single internal consumer applies items in order, and PST writing is single-threaded. Never call
/// <c>Add*</c> after <see cref="Complete"/>.</para>
///
/// <para><b>Sync or async.</b> Both surfaces write to the same bounded queue. The sync <c>Add*</c> block
/// the calling thread when the queue is full; the <c>Add*Async</c> variants <em>await</em> free space
/// instead (better for async hosts) and accept a <see cref="CancellationToken"/>. Finish with either
/// <see cref="Complete"/> or <see cref="CompleteAsync"/>. Don't mix a sync <c>Complete</c> with async
/// producers still in flight — pick one style per session.</para>
///
/// <para><b>Items.</b> Each item is addressed by a <c>folderPath</c> using '/' or '\' separators
/// (e.g. <c>"Inbox"</c>, <c>"Projects/2026"</c>), or by a path <see cref="FolderPath"/> builds: from exact names,
/// from the folder that has a role, or from a folder of the file by its node ID. Intermediate folders are created
/// automatically. A new folder takes the container class of the first item type added to it.</para>
///
/// <para><b>Errors.</b> An item the writer cannot write is left out and listed in <see cref="Failures"/>, unless
/// <see cref="StopOnItemError"/> is set. What stops the export (a full disk, a damaged source, an item with
/// <see cref="StopOnItemError"/>) is thrown by the calls that wait for the export's work, <see cref="Complete"/>,
/// <see cref="CompleteAsync"/>, <see cref="Checkpoint"/> and <see cref="CheckpointAsync"/>, as it was thrown, the
/// same exception from each, as awaiting a task that failed does. The calls that only hand work over, <c>Add*</c>,
/// <see cref="EnsureFolder"/> and <see cref="SetSpecialFolder"/>, throw an <see cref="InvalidOperationException"/>
/// once the export has stopped (the <c>*Async</c> ones fail their task with it), with what stopped it as its
/// <see cref="Exception.InnerException"/>; they throw one as well after <see cref="Complete"/>. A wrong argument
/// throws at once, in the calling thread, also from the <c>*Async</c> methods. A progress handler that throws stops
/// nothing: progress is only told, and the handler's exception is ignored.</para>
///
/// <para><b>Splitting.</b> Use <see cref="CreateSplit"/> with a byte threshold to roll over to a new
/// PST file once the current one reaches that size; each part is a standalone PST that recreates the
/// folder tree for the items it holds. <see cref="Complete"/> returns one <see cref="PstPart"/> per file.
/// Even a plain <see cref="Create(string,string,int,IProgress{ExportProgress},int,bool)"/> (single-file) export
/// rolls into numbered parts automatically if it would otherwise exceed the writer's ~47 GB single-file
/// limit, so a large import never fails on size. Only a caller-owned output stream cannot roll.</para>
///
/// <para><b>Crash resilience.</b> A producer may pause for any length of time (e.g. a source
/// disconnect) and resume calling <c>Add*</c> — there is no idle timeout. For durability across a
/// process crash, use <see cref="CreateResumable"/> and call <see cref="Checkpoint"/> to seal the
/// current part as a standalone PST mid-export; a crash then costs only the items added since the last
/// checkpoint. After a restart, <see cref="Resume"/> reopens the set and continues at the next part,
/// leaving finished parts intact — your producer replays the items it added since its last checkpoint.</para>
///
/// <para><b>An export that is not completed.</b> A PST is whole only once <see cref="Complete"/> has written its
/// header. When the session is disposed without it, or completing fails or is cancelled, the file of the part
/// that was being written is removed again: it would look like a PST and be none. Parts finished before stay,
/// and so does a stream the caller gave.</para>
///
/// <para><b>Compression.</b> Pass <c>compress: true</c> to any file-backed factory and each part is
/// zipped into a sibling <c>.pst.zip</c> the moment it closes, on a background task — the writer moves
/// straight on to the next part without waiting. The raw <c>.pst</c> is deleted only once its archive
/// is fully written, so nothing is ever lost to a crash mid-compression. <see cref="Complete"/> /
/// <see cref="CompleteAsync"/> wait for any still-running compression before returning; a
/// <see cref="PstPart.WhenReady"/> task is available per part if you need to know sooner. A zipped
/// part must be extracted before Outlook (or any other PST reader) can open it.</para>
/// </summary>
public sealed class PstExportSession : IDisposable, IAsyncDisposable
{
    private sealed class WorkItem
    {
        public string FolderPath = string.Empty;
        public MessageItem? Item;
        public string? ContainerClass;
        // Non-null → gives the folder at FolderPath a standard-folder role; carries no item.
        public SpecialFolder? Special;
        // Non-null → a checkpoint barrier: the consumer seals the current part in order and completes
        // this with the finalized part (or null if nothing new since the previous part boundary).
        public TaskCompletionSource<PstPart?>? Checkpoint;
    }

    // The standard-folder roles handed out so far. The consumer thread changes the list, under _manifestLock, so that
    // the manifest can be written from another thread.
    private readonly List<(string Path, SpecialFolder Kind)> _specialFolders = new List<(string, SpecialFolder)>();
    private long _bytesInFinishedParts;
    private long _bytesInLastFinishedPart;
    private readonly List<ExportItemError> _failures = new List<ExportItemError>();
    // Where a resumable export remembers between runs which parts it finished and which roles its folders have; null
    // when it does not. The parts are those of this run and of the runs it continues: the file names them, so parts
    // an earlier export left at the same place are never taken for parts of this one.
    private volatile string? _manifestFile;
    private readonly List<(int Index, string Name)> _manifestParts = new List<(int, string)>();
    private readonly object _manifestLock = new object();

    /// <summary>
    /// When false (the default), an item that cannot be written, for instance because one of its
    /// attachments cannot be read, is left out and listed in <see cref="Failures"/>, and the export
    /// goes on. When true, the first such item fails the whole export, as every later call then throws.
    /// </summary>
    public bool StopOnItemError { get; set; }

    /// <summary>
    /// The directory where the temporary file is made that holds the listings of the folders (the subject, sender and
    /// recipients of each message) until a part is completed, once there are too many to keep in memory; the
    /// directory for temporary files (<see cref="Path.GetTempPath"/>) when null. Name one on an encrypted volume, or
    /// one with room, where that directory is neither.
    /// </summary>
    /// <remarks>
    /// The file is for the user who runs the export alone, and goes when the part is completed or the session is
    /// disposed; on Linux and macOS it has no name from the moment it is made, so not even a process that is killed
    /// leaves it behind. Where it cannot be made, the listings stay in memory. Set this before the items: it counts
    /// for a temporary file made after it is set.
    /// </remarks>
    public string? SpoolDirectory
    {
        get => _spoolDirectory;
        set => _spoolDirectory = value;
    }
    private volatile string? _spoolDirectory;

    // How many rows of the listings a store keeps in memory (see StoreWriter.MaxRowsInMemory); fewer in the tests.
    internal int MaxRowsInMemory
    {
        get => _maxRowsInMemory;
        set => _maxRowsInMemory = value;
    }
    private volatile int _maxRowsInMemory = StoreWriter.DefaultMaxRowsInMemory;

    /// <summary>The items that could not be written so far and were left out.</summary>
    public IReadOnlyList<ExportItemError> Failures
    {
        get { lock (_failures) return _failures.ToArray(); }
    }
    private volatile bool _currentPartCounted;
    private readonly Func<int, PstOutputStream> _openOutput; // creates the N-th part (1-based)
    private readonly Func<int, string> _partName;
    private readonly bool _ownsOutputs;
    private readonly bool _compress;
    private readonly SemaphoreSlim _compressionGate = new SemaphoreSlim(1, 1); // one zip job at a time
    private readonly List<Task> _compressionTasks = new List<Task>();
    private readonly long _maxBytes; // 0 = never split
    private readonly string _displayName;
    private readonly WorkQueue<WorkItem> _queue;             // bounded → backpressure (sync + async)
    // The single ordered writer runs on a thread of its own and completes this when it has stopped.
    private readonly TaskCompletionSource<bool> _consumerDone = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly List<PstPart> _parts = new List<PstPart>();
    private readonly IProgress<ExportProgress>? _progress;   // optional progress sink
    private readonly int _progressInterval;                  // report every N items
    private readonly bool _supportsCheckpoint;               // true when parts get distinct file names
    private readonly bool _canRoll;                          // true when we own the outputs (can open a new part)
    private readonly long _rollThreshold;                    // a part stays below this many bytes
    private readonly int _regionLimit;                       // the regions the items of a part may fill

    // Default size an unsplit file-backed export keeps a part below before it rolls into the next numbered part.
    // No part may grow past the regions the items of a file may fill (PstConstants.MaxSingleFileBytes); completing
    // it may take some more, and it stays below the size at which Outlook warns that a data file is nearly full.
    private const long DefaultAutoRollBytes = 44L * 1024 * 1024 * 1024;

    private StoreWriter _store;
    private PstOutputStream? _output;                        // null when the file is changed in place
    private readonly InPlaceFile? _inPlace;                  // the file changed in place, if it is
    private int _released;
    private int _partIndex = 1;
    private long _itemsWritten;
    private long _itemsInCurrentPart;
    private bool _foldersInCurrentPart;                      // a folder was asked for by name, without an item
    private bool _currentPartIsCopy;                         // the part holds what a copy took over from its source
    private bool _storeHasSourceFolders;                     // the store is the copy or the file changed, not a later part
    // The folders of the file copied or changed that a path may start at (FolderPath.FromNid), with the paths they
    // have there, by which later parts, new stores, find them. Never changed after the constructor.
    private readonly Dictionary<uint, string> _sourceFolderPaths = new Dictionary<uint, string>();
    private volatile Exception? _fault;
    private int _completed;

    private PstExportSession(Func<int, PstOutputStream> openOutput, Func<int, string> partName,
        bool ownsOutputs, long maxBytes, string storeDisplayName, int queueCapacity,
        IProgress<ExportProgress>? progress, int progressInterval,
        bool supportsCheckpoint = false, int startPartIndex = 1, long autoRollBytes = 0,
        bool compress = false, Action<StoreWriter, PstOutputStream?>? begin = null, InPlaceFile? inPlace = null,
        int regionLimit = PstConstants.MaxAMapRegions)
    {
        // Checked before a file is opened, which a failure would leave behind.
        if (queueCapacity < 1)
            throw new ArgumentOutOfRangeException(nameof(queueCapacity), queueCapacity, "The queue needs room for one item at least.");
        _openOutput = openOutput;
        _partName = partName;
        _ownsOutputs = ownsOutputs;
        _compress = compress;
        _maxBytes = maxBytes;
        _displayName = storeDisplayName;
        _progress = progress;
        _progressInterval = progressInterval > 0 ? progressInterval : 1;
        _supportsCheckpoint = supportsCheckpoint;
        // A part stays below the caller's split size if given, otherwise below the default, and never grows past the
        // regions the items of a file may fill. A caller-owned output stream can't roll; the writer refuses what
        // does not fit in it.
        _canRoll = ownsOutputs;
        _regionLimit = regionLimit;
        long requested = maxBytes > 0 ? maxBytes : (autoRollBytes > 0 ? autoRollBytes : DefaultAutoRollBytes);
        _rollThreshold = Math.Min(requested, (long)regionLimit * PstConstants.AMapSpan);
        _partIndex = startPartIndex;
        _inPlace = inPlace;
        _currentPartIsCopy = begin != null && inPlace == null;
        if (inPlace == null) _output = _openOutput(_partIndex);
        _store = new StoreWriter { StoreDisplayName = _displayName, RegionLimit = regionLimit };
        try
        {
            if (begin != null)
            {
                begin(_store, _output);
                // A copy is named as its source unless told otherwise, and later parts are new stores that get
                // the roles of the source as the first part has them.
                _displayName = _store.StoreDisplayName;
                _specialFolders.AddRange(_store.CopiedRolePaths());
                _sourceFolderPaths = _store.CopiedFolderPaths();
                _storeHasSourceFolders = true;
            }
            else
            {
                _store.Begin(_output!);
            }
        }
        catch
        {
            Release();
            throw;
        }
        _queue = new WorkQueue<WorkItem>(queueCapacity);
        // The consumer does synchronous, potentially long block writes and waits for items without the thread
        // pool, so producers that block pool threads on a full queue cannot starve it.
        new Thread(ConsumeLoop) { IsBackground = true, Name = "OutlookPst writer" }.Start();
    }

    /// <summary>Creates a session that writes a PST file at <paramref name="path"/>. Stays a single
    /// file for ordinary exports; if the data would exceed the writer's ~47 GB single-file limit it
    /// rolls into numbered parts (<paramref name="path"/>, "name-002.ext", …) automatically rather than
    /// failing. Pass <paramref name="progress"/> to receive periodic <see cref="ExportProgress"/> updates
    /// (every <paramref name="progressInterval"/> items, plus a final snapshot). Pass
    /// <paramref name="compress"/> to zip each part in the background as it closes.</summary>
    public static PstExportSession Create(string path, string storeDisplayName = "Personal Folders",
        int queueCapacity = 1024, IProgress<ExportProgress>? progress = null, int progressInterval = 256,
        bool compress = false)
    {
        return new PstExportSession(
            OpenPartAt(path),
            i => PartPath(path, i), ownsOutputs: true, maxBytes: 0, storeDisplayName, queueCapacity,
            progress, progressInterval, compress: compress);
    }

    // Test seam: a file-backed session that rolls at a caller-chosen (small) size, or whose files may fill fewer
    // regions, so the auto-roll behavior can be exercised without generating multiple gigabytes.
    internal static PstExportSession CreateWithAutoRoll(string path, long autoRollBytes,
        string storeDisplayName = "Personal Folders", int queueCapacity = 1024, bool compress = false,
        int regionLimit = PstConstants.MaxAMapRegions)
    {
        return new PstExportSession(
            OpenPartAt(path),
            i => PartPath(path, i), ownsOutputs: true, maxBytes: 0, storeDisplayName, queueCapacity,
            progress: null, progressInterval: 256, autoRollBytes: autoRollBytes, compress: compress,
            regionLimit: regionLimit);
    }

    // Test seam: a session over outputs the test makes, which it owns as it owns the files it makes itself.
    internal static PstExportSession CreateOver(Func<int, PstOutputStream> openOutput, Func<int, string> partName) =>
        new PstExportSession(openOutput, partName, ownsOutputs: true, maxBytes: 0, "Personal Folders", queueCapacity: 1024,
            progress: null, progressInterval: 256);

    /// <summary>
    /// Creates a session that writes a copy of <paramref name="source"/> to <paramref name="path"/> and adds the
    /// items given to it, as an update of the file: everything the source holds is taken over as it is (mails,
    /// calendars, contacts, tasks, notes, views, search folders, named properties), except what
    /// <see cref="PstChangeOptions.LeaveOut"/> names. Folder paths name the folders of the source by their names from
    /// the top of its folders; the folders keep their roles. Only the folders that change are written anew.
    /// </summary>
    /// <remarks>
    /// The copy is made here, before this returns; it reads every block of the source once. The source is only
    /// read, and must stay open until <see cref="Complete"/> returns. <paramref name="path"/> must be another file;
    /// it is opened for this session alone, and an existing file there is replaced only once it is.
    /// When the items added make the file grow past the size at which an export rolls into a new part, that part
    /// is a new store, as with <see cref="Create(string,string,int,IProgress{ExportProgress},int,bool)"/>; the
    /// roles of the source go with it.
    /// </remarks>
    /// <exception cref="NotSupportedException">The source is an OST file, or an ANSI PST of Outlook 97 to 2002.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="path"/> names the source, also through symbolic links; or
    /// <see cref="PstChangeOptions.LeaveOut"/> names something the source does not have, or a folder that cannot be left out.
    /// </exception>
    /// <exception cref="IOException">
    /// The file at <paramref name="path"/> is open: in another program, or as the source under another name (a hard
    /// link, a short name, a folder reached twice). Nothing is written to it.
    /// </exception>
    /// <exception cref="PstFormatException">The source is damaged. The file at <paramref name="path"/> is removed again.</exception>
    public static PstExportSession CreateCopy(PstFile source, string path, PstCopyOptions? options = null,
        int queueCapacity = 1024, IProgress<ExportProgress>? progress = null, int progressInterval = 256) =>
        CreateCopyWithRegionLimit(source, path, options, queueCapacity, progress, progressInterval, PstConstants.MaxAMapRegions);

    // Test seam: a copy whose files may fill fewer regions.
    internal static PstExportSession CreateCopyWithRegionLimit(PstFile source, string path, PstCopyOptions? options,
        int queueCapacity, IProgress<ExportProgress>? progress, int progressInterval, int regionLimit)
    {
        if (source == null) throw new ArgumentNullException(nameof(source));
        if (path == null) throw new ArgumentNullException(nameof(path));
        // Writing the copy over the file it is read from would destroy both. A file can have more than one name: a
        // path through a link, a second link to it, a short name, a folder mounted twice. Names that differ only in
        // links are refused here; for the others, OpenCopyPart cannot take the file while the source has it open.
        if (source.FilePath is { } sourcePath && SamePath(sourcePath, path))
            throw new ArgumentException("The copy has to be written to another file than the one it is made from.", nameof(path));
        bool opened = false;
        try
        {
            return new PstExportSession(
                i =>
                {
                    var part = OpenCopyPart(PartPath(path, i));
                    if (i <= 1) opened = true;
                    return part;
                },
                i => PartPath(path, i), ownsOutputs: true, maxBytes: 0, options?.StoreDisplayName ?? string.Empty,
                queueCapacity, progress, progressInterval,
                begin: (store, output) => store.BeginCopy(output!, source, options), regionLimit: regionLimit);
        }
        catch
        {
            // Only a file this copy opened is removed: one it could not open may be the source under another name.
            if (opened) DeleteUnfinished(path);
            throw;
        }
    }

    // A part of a copy is opened without being cut, and only by this session. The source is open for reading while
    // the copy is written, so if the part is the source under another name, the source holds it against this and
    // the open fails before anything is written (on Linux and macOS through the advisory lock .NET takes for
    // FileShare). The part is cut to nothing only once it is this session's.
    // A symbolic link planted at the part's name is refused, as for every other part (see OpenPartFile).
    private static PstOutputStream OpenCopyPart(string path)
    {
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

    // True when two paths name the same file: as they are, or with the symbolic links on the way followed.
    private static bool SamePath(string a, string b)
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
            foreach (string name in full.Substring(root.Length).Split(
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
    /// Creates a session that changes the PST file at <paramref name="path"/> in place: the items given to it are
    /// added, and what <paramref name="options"/> names is moved, renamed, marked as read or unread, changed or left
    /// out. Everything else stays where it is in the file; only the folders that change are written anew. Folder
    /// paths name the folders of the file by their names from the top of its folders.
    /// </summary>
    /// <remarks>
    /// <para>The file is opened for writing here, and others can only read it until the session is completed or
    /// disposed. Windows holds others to that; on Linux and macOS nothing keeps a second process from changing the
    /// file at the same time, which ruins it, so make sure there that only one does.
    /// Nothing the file uses is written over: what changes goes to space that is free, and
    /// <see cref="Complete"/> switches the file over to it by writing its header last. If the process stops before
    /// that, the file is what it was; a session disposed without <see cref="Complete"/> leaves it so as well.</para>
    /// <para>A file changed in place does not roll into further parts: it can grow up to the limit of the format.
    /// Messages that do not change are not read, so a damaged one is not noticed, as it is by
    /// <see cref="CreateCopy"/>; it stays as it is.</para>
    /// </remarks>
    /// <exception cref="NotSupportedException">The file is an OST file, or an ANSI PST of Outlook 97 to 2002.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="options"/> names something the file does not have, or a change the file cannot take, such as
    /// leaving out a folder Outlook needs.
    /// </exception>
    /// <exception cref="PstFormatException">The file is damaged. It is left as it is.</exception>
    /// <exception cref="IOException">The file cannot be opened for writing, for instance because Outlook has it open.</exception>
    public static PstExportSession Update(string path, PstUpdateOptions? options = null, int queueCapacity = 1024,
        IProgress<ExportProgress>? progress = null, int progressInterval = 256) =>
        Update(path, options, handle => new UpdateTarget(handle, ownsHandle: false), queueCapacity, progress, progressInterval);

    // Test seam: the tests put a target in place that stops writing at a chosen point, as a crash would.
    internal static PstExportSession Update(string path, PstUpdateOptions? options, Func<SafeFileHandle, UpdateTarget> openTarget,
        int queueCapacity = 1024, IProgress<ExportProgress>? progress = null, int progressInterval = 256)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        var inPlace = InPlaceFile.Open(Path.GetFullPath(path), openTarget, options?.VerifyReferenceCounts ?? false);
        try
        {
            return new PstExportSession(
                _ => throw new InvalidOperationException("A file changed in place does not roll into further parts."),
                _ => inPlace.Path, ownsOutputs: false, maxBytes: 0, options?.StoreDisplayName ?? string.Empty,
                queueCapacity, progress, progressInterval,
                begin: (store, _) => store.BeginUpdate(inPlace.File, inPlace.Updater, options), inPlace: inPlace);
        }
        catch
        {
            inPlace.Dispose(); // the session gave up the change already; this only closes the file
            throw;
        }
    }

    // A file changed in place: the file as it is read, and the change written into it.
    internal sealed class InPlaceFile : IDisposable
    {
        private readonly SafeFileHandle _handle;
        private readonly UpdateTarget _target;

        private InPlaceFile(string path, SafeFileHandle handle, PstFile file, UpdateTarget target, NdbUpdater updater)
        {
            Path = path;
            _handle = handle;
            File = file;
            _target = target;
            Updater = updater;
        }

        public string Path { get; }
        public PstFile File { get; }
        public NdbUpdater Updater { get; }

        public static InPlaceFile Open(string path, Func<SafeFileHandle, UpdateTarget> openTarget, bool verifyReferenceCounts = false)
        {
            var handle = System.IO.File.OpenHandle(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            PstFile? file = null;
            UpdateTarget? target = null;
            try
            {
                file = PstFile.Open(handle, path);
                target = openTarget(handle);
                return new InPlaceFile(path, handle, file, target, new NdbUpdater(file.Nodes, target, verifyReferenceCounts));
            }
            catch
            {
                target?.Dispose();
                file?.Dispose();
                handle.Dispose();
                throw;
            }
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) == 1) return;
            File.Dispose();
            _target.Dispose();
            _handle.Dispose();
        }

        private int _disposed;
    }

    /// <summary>
    /// Creates a session that writes the PST to <paramref name="output"/>, which has to be writable, seekable and
    /// empty. The caller keeps the stream: it is neither closed nor removed, also when the export fails, and the
    /// export does not roll into parts.
    /// </summary>
    /// <exception cref="ArgumentException"><paramref name="output"/> cannot be written or cannot seek.</exception>
    public static PstExportSession Create(Stream output, string storeDisplayName = "Personal Folders",
        int queueCapacity = 1024, IProgress<ExportProgress>? progress = null, int progressInterval = 256)
    {
        if (output == null) throw new ArgumentNullException(nameof(output));
        var wrapped = new PstOutputStream(output, leaveOpen: true);
        return new PstExportSession(
            i => i == 1 ? wrapped : throw new InvalidOperationException("Caller-owned output cannot be split."),
            _ => "(stream)", ownsOutputs: false, maxBytes: 0, storeDisplayName, queueCapacity, progress, progressInterval);
    }

    /// <summary>
    /// Creates a split export: the first file is <paramref name="path"/>, then "name-002.ext",
    /// "name-003.ext", … A new file is started before an item that would take the current one past
    /// <paramref name="maxBytesPerFile"/> once it is completed, so every file stays below it, except one that holds
    /// a single item larger than that. A threshold above the size a PST may grow to (about 47 GB) counts as that.
    /// </summary>
    public static PstExportSession CreateSplit(string path, long maxBytesPerFile,
        string storeDisplayName = "Personal Folders", int queueCapacity = 1024,
        IProgress<ExportProgress>? progress = null, int progressInterval = 256, bool compress = false)
    {
        CheckSizeLimit(maxBytesPerFile, optional: false);
        return new PstExportSession(
            OpenPartAt(path),
            i => PartPath(path, i), ownsOutputs: true, maxBytesPerFile, storeDisplayName, queueCapacity,
            progress, progressInterval, supportsCheckpoint: true, compress: compress);
    }

    /// <summary>
    /// Creates a resumable, checkpointable export. Parts are named like <see cref="CreateSplit"/>
    /// (<paramref name="path"/>, "name-002.ext", …) but a new part is only started when you call
    /// <see cref="Checkpoint"/> — or, if <paramref name="maxBytesPerFile"/> is non-zero, also on size.
    /// Each checkpoint writes a durable, standalone PST, so a later crash costs you only the items
    /// added since the last one. After a restart, reopen the set with <see cref="Resume"/>.
    /// </summary>
    /// <remarks>
    /// Until it completes, the export keeps <c>{path}.resume</c> next to the first part: the parts it finished and
    /// the roles of its folders, for <see cref="Resume"/>. A new export at the same place starts a new list, so it
    /// never goes on with the parts of an earlier one, though it does not delete them.
    /// </remarks>
    public static PstExportSession CreateResumable(string path, long maxBytesPerFile = 0,
        string storeDisplayName = "Personal Folders", int queueCapacity = 1024,
        IProgress<ExportProgress>? progress = null, int progressInterval = 256, bool compress = false)
    {
        CheckSizeLimit(maxBytesPerFile, optional: true);
        var session = new PstExportSession(
            OpenPartAt(path),
            i => PartPath(path, i), ownsOutputs: true, maxBytesPerFile, storeDisplayName, queueCapacity,
            progress, progressInterval, supportsCheckpoint: true, compress: compress);
        // A new export takes over neither the parts nor the roles of an earlier one at the same place.
        session._manifestFile = ManifestPath(path);
        session.SaveManifest();
        return session;
    }

    /// <summary>
    /// Resumes a checkpointed export after a restart and continues at the part after the last one it finished,
    /// leaving every finished part untouched. Your producer should replay only the items it added since its last
    /// successful <see cref="Checkpoint"/>.
    /// </summary>
    /// <remarks>
    /// An export started with <see cref="CreateResumable"/> (or resumed) keeps a small file next to the first part,
    /// <c>{path}.resume</c>, that names the parts it finished and the roles of its folders; it is removed when the
    /// export completes. Only those parts are taken as finished, so parts of an earlier export at the same place,
    /// zipped or not, are never mistaken for parts of this one. Without that file (an export that was completed, or
    /// one not started as resumable) the parts on disk are scanned: <paramref name="path"/>, "name-002.ext", … up to
    /// the first that is missing or was not finished (no header, or a file still being written next to an archive of
    /// the same name).
    /// </remarks>
    public static PstExportSession Resume(string path, long maxBytesPerFile = 0,
        string storeDisplayName = "Personal Folders", int queueCapacity = 1024,
        IProgress<ExportProgress>? progress = null, int progressInterval = 256, bool compress = false)
    {
        CheckSizeLimit(maxBytesPerFile, optional: true);
        var manifest = ReadManifest(ManifestPath(path));
        var finished = manifest?.Parts ?? ScanFinishedParts(path);
        int next = finished.Count == 0 ? 1 : finished.Max(p => p.Index) + 1;
        var session = new PstExportSession(
            OpenPartAt(path),
            i => PartPath(path, i), ownsOutputs: true, maxBytesPerFile, storeDisplayName, queueCapacity,
            progress, progressInterval, supportsCheckpoint: true, startPartIndex: next, compress: compress);
        lock (session._manifestLock) session._manifestParts.AddRange(finished);
        session._manifestFile = ManifestPath(path);
        session.SaveManifest();
        foreach (var (folderPath, kind) in manifest?.Roles ?? [])
            session.SetSpecialFolder(folderPath, kind);
        return session;
    }

    // Makes the N-th part of an export at a path as a new file (see PartPath).
    private static Func<int, PstOutputStream> OpenPartAt(string path) =>
        i => new PstOutputStream(OpenPartFile(PartPath(path, i)));

    // Opens a part file for writing. It refuses to follow a symbolic link planted at the part's (predictable)
    // name, so a local attacker who can write the output directory cannot have the export truncate a file
    // elsewhere; a regular file at the path is overwritten as before, and a crashed part is rewritten on resume.
    private static FileStream OpenPartFile(string file)
    {
        RefuseSymlink(file);
        return new FileStream(file, FileMode.Create, FileAccess.ReadWrite);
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

    // A size limit for the parts has room for more than the head of a file; 0, where it is optional, is no limit.
    private static void CheckSizeLimit(long maxBytesPerFile, bool optional)
    {
        if ((maxBytesPerFile != 0 || !optional) && maxBytesPerFile <= PstConstants.FirstAMapOffset)
            throw new ArgumentOutOfRangeException(nameof(maxBytesPerFile), maxBytesPerFile,
                $"A part has to be allowed more than the {PstConstants.FirstAMapOffset} bytes before the first allocation map of a file.");
    }

    // The file name of the N-th part: part 1 is the given path; later parts get a "-NNN" suffix.
    private static string PartPath(string path, int index)
    {
        if (index <= 1) return path;
        string dir = Path.GetDirectoryName(path) ?? string.Empty;
        string name = Path.GetFileNameWithoutExtension(path);
        string ext = Path.GetExtension(path);
        return Path.Combine(dir, $"{name}-{index:D3}{ext}");
    }

    // The parts on disk from the first up to the first that is missing or was not finished.
    private static List<(int Index, string Name)> ScanFinishedParts(string path)
    {
        var parts = new List<(int Index, string Name)>();
        for (int i = 1; ; i++)
        {
            string file = PartPath(path, i);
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

    /// <summary>
    /// Bytes written to the current part so far (lags queued-but-unwritten items). It starts again
    /// from zero whenever the export rolls over into a new part, so it does not say how much has been
    /// exported in all; <see cref="TotalBytesWritten"/> does.
    /// </summary>
    public long Position => OutputPosition;

    // How far the current part reaches: the end of what is written to it, or of the file changed in place.
    private long OutputPosition => _inPlace != null ? _inPlace.Updater.FileEnd : _output!.Position;

    /// <summary>
    /// Bytes written to all parts so far, the finished ones and the current one (lags
    /// queued-but-unwritten items). Use this to stop adding content at a size.
    /// </summary>
    public long TotalBytesWritten => Interlocked.Read(ref _bytesInFinishedParts) + (_currentPartCounted ? 0 : OutputPosition);

    // ----- sync producers (block on backpressure) -----

    /// <summary>Queues a fully-built message into <paramref name="folderPath"/>. Thread-safe; blocks if the queue is full.</summary>
    public void AddMessage(string folderPath, MessageItem item, string? containerClass = null)
    {
        if (item == null) throw new ArgumentNullException(nameof(item));
        Enqueue(new WorkItem { FolderPath = folderPath, Item = item, ContainerClass = containerClass });
    }

    /// <summary>Queues a contact. Thread-safe.</summary>
    public void AddContact(string folderPath, ContactItem contact) =>
        AddMessage(folderPath, NotNull(contact).ToMessageItem(), "IPF.Contact");

    /// <summary>Queues a calendar appointment. Thread-safe.</summary>
    public void AddAppointment(string folderPath, AppointmentItem appointment) =>
        AddMessage(folderPath, NotNull(appointment).ToMessageItem(), "IPF.Appointment");

    /// <summary>Queues a task. Thread-safe.</summary>
    public void AddTask(string folderPath, TaskItem task) =>
        AddMessage(folderPath, NotNull(task).ToMessageItem(), "IPF.Task");

    /// <summary>Queues a sticky note. Thread-safe.</summary>
    public void AddNote(string folderPath, NoteItem note) =>
        AddMessage(folderPath, NotNull(note).ToMessageItem(), "IPF.StickyNote");

    /// <summary>
    /// Pre-creates a folder and sets its container class. A folder that exists keeps its class when it has one, holds
    /// items, has a role or is a folder of the file copied or changed; so does Deleted Items. Thread-safe.
    /// </summary>
    public void EnsureFolder(string folderPath, string? containerClass = null) =>
        Enqueue(new WorkItem { FolderPath = folderPath, Item = null!, ContainerClass = containerClass });

    // ----- async producers (await backpressure; cancellable) -----

    /// <summary>
    /// Gives the folder at <paramref name="folderPath"/> the role of one of Outlook's standard folders
    /// (creating the folder if needed), in this part and in every later one. Thread-safe.
    /// </summary>
    public void SetSpecialFolder(string folderPath, SpecialFolder kind) =>
        Enqueue(new WorkItem { FolderPath = folderPath, Item = null!, Special = kind });

    /// <summary>Awaitable counterpart to <see cref="SetSpecialFolder"/>. Thread-safe.</summary>
    public Task SetSpecialFolderAsync(string folderPath, SpecialFolder kind, CancellationToken cancellationToken) =>
        EnqueueAsync(new WorkItem { FolderPath = folderPath, Item = null!, Special = kind }, cancellationToken);

    /// <summary>Awaitably queues a message, awaiting free queue space instead of blocking. Thread-safe.</summary>
    public Task AddMessageAsync(string folderPath, MessageItem item, string? containerClass = null, CancellationToken cancellationToken = default)
    {
        if (item == null) throw new ArgumentNullException(nameof(item));
        return EnqueueAsync(new WorkItem { FolderPath = folderPath, Item = item, ContainerClass = containerClass }, cancellationToken);
    }

    /// <summary>Awaitably queues a contact. Thread-safe.</summary>
    public Task AddContactAsync(string folderPath, ContactItem contact, CancellationToken cancellationToken = default) =>
        AddMessageAsync(folderPath, NotNull(contact).ToMessageItem(), "IPF.Contact", cancellationToken);

    /// <summary>Queues a distribution list into a contacts folder. Thread-safe.</summary>
    public void AddDistributionList(string folderPath, DistributionListItem list) =>
        AddMessage(folderPath, NotNull(list).ToMessageItem(), "IPF.Contact");

    /// <summary>Awaitably queues a distribution list into a contacts folder. Thread-safe.</summary>
    public Task AddDistributionListAsync(string folderPath, DistributionListItem list, CancellationToken cancellationToken) =>
        AddMessageAsync(folderPath, NotNull(list).ToMessageItem(), "IPF.Contact", cancellationToken);

    /// <summary>Awaitably queues a calendar appointment. Thread-safe.</summary>
    public Task AddAppointmentAsync(string folderPath, AppointmentItem appointment, CancellationToken cancellationToken = default) =>
        AddMessageAsync(folderPath, NotNull(appointment).ToMessageItem(), "IPF.Appointment", cancellationToken);

    /// <summary>Awaitably queues a task. Thread-safe.</summary>
    public Task AddTaskAsync(string folderPath, TaskItem task, CancellationToken cancellationToken = default) =>
        AddMessageAsync(folderPath, NotNull(task).ToMessageItem(), "IPF.Task", cancellationToken);

    /// <summary>Awaitably queues a sticky note. Thread-safe.</summary>
    public Task AddNoteAsync(string folderPath, NoteItem note, CancellationToken cancellationToken = default) =>
        AddMessageAsync(folderPath, NotNull(note).ToMessageItem(), "IPF.StickyNote", cancellationToken);

    /// <summary>Awaitably pre-creates a folder and sets its container class. Thread-safe.</summary>
    public Task EnsureFolderAsync(string folderPath, string? containerClass = null, CancellationToken cancellationToken = default) =>
        EnqueueAsync(new WorkItem { FolderPath = folderPath, Item = null!, ContainerClass = containerClass }, cancellationToken);

    // ----- checkpointing (durable part boundaries for crash resilience) -----

    /// <summary>
    /// Seals the current part to disk as a durable, standalone PST and starts the next one, so
    /// everything queued before this call survives a later crash. Returns the finalized part, or
    /// <c>null</c> if nothing new had been added since the previous part boundary. Only valid on a
    /// split/resumable session (see <see cref="CreateSplit"/> / <see cref="CreateResumable"/> /
    /// <see cref="Resume"/>) — otherwise throws. Thread-safe; blocks until the write completes. Items
    /// enqueued on other threads concurrently with this call may land in either part.
    /// </summary>
    public PstPart? Checkpoint()
    {
        var barrier = NewCheckpointBarrier();
        Enqueue(new WorkItem { Checkpoint = barrier });
        // Waiting on the task blocks this thread only; the writer completes it from its own thread.
        return barrier.Task.GetAwaiter().GetResult();
    }

    /// <summary>Awaitable counterpart to <see cref="Checkpoint"/>. The token guards the enqueue only;
    /// once the barrier is accepted, the checkpoint runs to completion.</summary>
    public async Task<PstPart?> CheckpointAsync(CancellationToken cancellationToken = default)
    {
        var barrier = NewCheckpointBarrier();
        await EnqueueAsync(new WorkItem { Checkpoint = barrier }, cancellationToken).ConfigureAwait(false);
        return await barrier.Task.ConfigureAwait(false);
    }

    private static T NotNull<T>(T item, [System.Runtime.CompilerServices.CallerArgumentExpression(nameof(item))] string? name = null)
        where T : class =>
        item ?? throw new ArgumentNullException(name);

    private TaskCompletionSource<PstPart?> NewCheckpointBarrier()
    {
        if (!_supportsCheckpoint)
            throw new InvalidOperationException(
                "Checkpoint requires a split or resumable session (CreateSplit / CreateResumable / Resume).");
        return new TaskCompletionSource<PstPart?>(TaskCreationOptions.RunContinuationsAsynchronously);
    }

    // A call that hands work over, once the export has stopped: what stopped it is the inner exception.
    private void ThrowIfFaulted()
    {
        var fault = _fault;
        if (fault != null) throw new InvalidOperationException("The export has stopped: " + fault.Message, fault);
    }

    // A call that waits for the work of the export, once the export has stopped: what stopped it, as it was thrown.
    private void RethrowFault()
    {
        if (_fault is { } fault) ExceptionDispatchInfo.Capture(fault).Throw();
    }

    // Blocks while the queue is full (the backpressure). The queue refuses items once the session is completed or
    // the writer has failed.
    private void Enqueue(WorkItem work)
    {
        CheckFolder(work.FolderPath);
        ThrowIfStopped(work);
        if (!_queue.TryAdd(work)) ThrowRefused(work);
    }

    // Not async itself, so that a folder path that names no folder throws here and not in the task.
    private Task EnqueueAsync(WorkItem work, CancellationToken cancellationToken)
    {
        CheckFolder(work.FolderPath);
        return EnqueueCoreAsync(work, cancellationToken);
    }

    // A path that starts at a folder of the file by its node ID is checked where it is given: only the folders of the
    // file copied or changed have node IDs the caller can know.
    private void CheckFolder(string? folderPath)
    {
        if (!FolderPath.HasStart(folderPath)) return;
        FolderPath.Parse(folderPath, out var start);
        if (start.Kind == FolderPath.StartKind.Nid && !_sourceFolderPaths.ContainsKey(start.Nid.Value))
            throw new ArgumentException(
                $"The folder path starts at folder 0x{start.Nid.Value:X}, which is not a folder of the file copied or changed at or below the top of its folders that can take items.",
                nameof(folderPath));
    }

    private async Task EnqueueCoreAsync(WorkItem work, CancellationToken cancellationToken)
    {
        ThrowIfStopped(work);
        if (!await _queue.TryAddAsync(work, cancellationToken).ConfigureAwait(false)) ThrowRefused(work);
        ThrowIfStopped(work);
    }

    private void ThrowRefused(WorkItem work)
    {
        ThrowIfStopped(work);
        throw new InvalidOperationException("Cannot add items after Complete().");
    }

    // A checkpoint waits for the work of the export, an item only hands work over: see "Errors" above.
    private void ThrowIfStopped(WorkItem work)
    {
        if (work.Checkpoint != null) RethrowFault();
        ThrowIfFaulted();
    }

    private void ConsumeLoop()
    {
        try
        {
            while (_queue.TryTake(out var work))
            {
                if (work.Checkpoint != null)
                {
                    // Seal the current part in order; skip (return null) if nothing new to make durable.
                    try { work.Checkpoint.TrySetResult(_itemsInCurrentPart > 0 ? RollToNextPart() : null); }
                    catch (Exception ex) { work.Checkpoint.TrySetException(ex); throw; }
                    continue;
                }

                // A part is sealed only when another item comes that would take it past the threshold once it is
                // completed, so the last part is never left empty. An item that does not fit in an empty part
                // either is written to it all the same: the part then grows past a threshold set by the caller,
                // or, past the size the items of a file may fill, the writer refuses the item.
                if (work.Item != null && _canRoll && (_itemsInCurrentPart > 0 || _currentPartIsCopy)
                    && OutputPosition + _store.BytesToComplete() + StoreWriter.EstimatedBytes(work.Item) > _rollThreshold)
                    RollToNextPart();

                // Set here, in the writer's thread, so that it counts for every part.
                _store.SpoolDirectory = _spoolDirectory;
                _store.MaxRowsInMemory = _maxRowsInMemory;

                // A later part is a new store, where a folder of the source is found by the path it has there.
                string path = work.FolderPath;
                if (!_storeHasSourceFolders && FolderPath.HasStart(path))
                {
                    FolderPath.Parse(path, out var start);
                    if (start.Kind == FolderPath.StartKind.Nid) path = FolderPath.Rebase(_sourceFolderPaths[start.Nid.Value], path);
                }

                // Folders asked for are made; for an item, only if the file changed lets items make them.
                var folder = _store.GetFolder(path, work.ContainerClass, create: work.Item == null || _store.CreatesMissingFolders);
                if (folder == null)
                {
                    var missing = new ArgumentException(
                        $"The file has no folder at '{FolderPath.Describe(work.FolderPath)}', and the change makes no folder for an item (PstUpdateOptions.CreateMissingFolders).",
                        "folderPath");
                    if (StopOnItemError) throw missing;
                    lock (_failures)
                        _failures.Add(new ExportItemError(work.FolderPath, work.Item!.Subject, work.Item.MessageClass, missing, work.Item.Tag));
                    continue;
                }

                if (work.Item == null && !work.Special.HasValue) _foldersInCurrentPart = true;
                if (work.Special.HasValue)
                {
                    // Remembered so that every later part gives the same folder the same role: by the path it has
                    // now, as a path that starts at a role or a node ID may lead elsewhere in a later part.
                    lock (_manifestLock)
                    {
                        _specialFolders.RemoveAll(s => s.Kind == work.Special.Value);
                        _specialFolders.Add((_store.PathOf(folder) ?? path, work.Special.Value));
                    }
                    _store.SetSpecialFolder(folder, work.Special.Value);
                    SaveManifest();
                }
                if (work.Item != null)
                {
                    try
                    {
                        _store.AddMessage(folder, work.Item);
                    }
                    catch (Exception ex) when (!StopOnItemError && !_store.IsDamaged)
                    {
                        // The store undid what it had written of the item, so the export can go on.
                        lock (_failures)
                            _failures.Add(new ExportItemError(work.FolderPath, work.Item.Subject, work.Item.MessageClass, ex, work.Item.Tag));
                        continue;
                    }
                    _itemsWritten++;
                    _itemsInCurrentPart++;
                    if (_progress != null && _itemsWritten % _progressInterval == 0)
                        Report(new ExportProgress(_itemsWritten, OutputPosition, _partIndex, false));
                }
            }
        }
        catch (Exception ex)
        {
            _fault = ex;
            // Don't leave a queued checkpoint's awaiter hanging on the fault, nor a producer waiting for space. A
            // checkpoint waits for the export's work, so it fails with what stopped the export.
            DropQueued(ex);
        }
        finally
        {
            _consumerDone.TrySetResult(true);
        }
    }

    // Finalizes the current store, closes its output, and (if enabled) kicks off background
    // compression before recording the durable part. Compression must only start once the file is
    // closed — the header/AMap patches in NdbWriter.Finalize() are still landing on disk up to that
    // point, so reading the file any earlier would race the last writes.
    private PstPart FinalizeCurrentPart()
    {
        var header = _store.Complete();
        // Counted as finished from here on, so the total never includes the part twice.
        _currentPartCounted = true;
        _bytesInLastFinishedPart = OutputPosition;
        Interlocked.Add(ref _bytesInFinishedParts, _bytesInLastFinishedPart);
        CloseCurrentOutput();
        string rawPath = _partName(_partIndex);
        string name = rawPath;
        Task ready = Task.CompletedTask;
        if (_compress && _ownsOutputs)
        {
            name = rawPath + ".zip";
            var task = Task.Run(() => PstPartCompressor.CompressAndReplaceAsync(rawPath, _compressionGate));
            _compressionTasks.Add(task);
            ready = task;
        }
        var part = new PstPart(name, header, ready);
        _parts.Add(part);
        if (_manifestFile != null)
        {
            lock (_manifestLock) _manifestParts.Add((_partIndex, Path.GetFileName(name)));
            SaveManifest();
        }
        return part;
    }

    private void CloseCurrentOutput()
    {
        if (_inPlace != null) { _inPlace.Dispose(); return; } // committed: the change is on the disk
        if (_ownsOutputs) { _output!.FlushToDisk(); _output.Dispose(); }
    }

    // Lets go of the current part without finishing it: a new file is removed again, a change in place is given up
    // and the file stays what it was.
    private void Release()
    {
        if (Interlocked.Exchange(ref _released, 1) == 1) return;
        try
        {
            _store.Dispose();
        }
        finally
        {
            if (_inPlace != null)
            {
                try
                {
                    _inPlace.Updater.Abort();
                }
                finally
                {
                    _inPlace.Dispose();
                }
            }
            else if (_ownsOutputs)
            {
                ReleaseOutput();
            }
        }
    }

    private void ReleaseOutput()
    {
        // A part whose store was not completed has no header and no B-trees: it is no PST, only a file that looks
        // like one, and is removed; that its last bytes could not be written (a full disk) does not matter then. One
        // whose store was completed is whole even if closing it failed, and stays.
        try
        {
            _output?.Dispose();
        }
        catch (Exception ex) when (!_currentPartCounted && ex is IOException or UnauthorizedAccessException)
        {
            // Removed below.
        }
        finally
        {
            if (!_currentPartCounted) DeleteUnfinished(_partName(_partIndex));
        }
    }

    private static void DeleteUnfinished(string path)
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

    // Finishes the last part; when that fails, or the writer failed before, lets go of it.
    private void FinalizeLastPart()
    {
        try
        {
            RethrowFault();
            if (LastPartIsEmpty)
            {
                // Started after a checkpoint or a resume, and nothing came for it: a PST with nothing but the
                // standard folders would be one more file to open and find empty. The part is not written.
                Release();
                _partIndex--;
                _currentPartCounted = true; // nothing of it counts
                Report(new ExportProgress(_itemsWritten, _bytesInLastFinishedPart, _partIndex, true));
                return;
            }
            FinalizeCurrentPart();
            Interlocked.Exchange(ref _released, 1);
        }
        catch
        {
            Release();
            throw;
        }
        Report(new ExportProgress(_itemsWritten, OutputPosition, _partIndex, true));
    }

    // Progress is only told: a handler that throws neither stops the export nor fails Complete, which would remove a
    // part that is fine or report a file that is complete as failed.
    private void Report(ExportProgress progress)
    {
        if (_progress == null) return;
        try
        {
            _progress.Report(progress);
        }
        catch (Exception)
        {
            // The handler's own affair.
        }
    }

    // The first part is always written, so an export of nothing is an empty PST. A later part is written only
    // when something was added to it; the roles of the standard folders, which every part repeats, are nothing.
    private bool LastPartIsEmpty =>
        _partIndex > 1 && _itemsInCurrentPart == 0 && !_foldersInCurrentPart && _ownsOutputs && _inPlace == null;

    private void OpenNextPart()
    {
        // The part counts as the current one only once it is open: until then the last one finished is.
        var output = _openOutput(_partIndex + 1);
        var store = new StoreWriter { StoreDisplayName = _displayName, RegionLimit = _regionLimit };
        try
        {
            store.Begin(output);
        }
        catch
        {
            store.Dispose();
            if (_ownsOutputs)
            {
                output.Dispose();
                DeleteUnfinished(_partName(_partIndex + 1));
            }
            throw;
        }

        _partIndex++;
        _output = output;
        _store = store;
        _currentPartCounted = false;
        foreach (var (path, kind) in _specialFolders)
            _store.SetSpecialFolder(_store.GetOrCreateFolder(path, null), kind);
        _itemsInCurrentPart = 0;
        _foldersInCurrentPart = false;
        _currentPartIsCopy = false;
        _storeHasSourceFolders = false;
    }

    // Seals the current part durably and opens the next; used by size-based splitting and Checkpoint.
    private PstPart RollToNextPart()
    {
        var part = FinalizeCurrentPart();
        try
        {
            OpenNextPart();
        }
        catch
        {
            // The part before is whole and closed, and there is none after it: nothing is left to finish or to
            // let go of. Complete() then says why the export stopped, and Dispose() has nothing to do.
            Interlocked.Exchange(ref _released, 1);
            throw;
        }
        return part;
    }

    /// <summary>
    /// Drains the queue and finalizes all PST files. Returns one part per file. Call once.
    /// </summary>
    /// <remarks>
    /// The first part is written even when nothing was added, as an empty PST. A part started by
    /// <see cref="Checkpoint"/> or <see cref="Resume"/> that nothing was added to is not written: the result
    /// then ends with the part before it.
    /// </remarks>
    public PstExportResult Complete()
    {
        if (Interlocked.Exchange(ref _completed, 1) == 1)
            throw new InvalidOperationException("Complete() has already been called.");

        _queue.Close();
        _consumerDone.Task.GetAwaiter().GetResult();   // drain (the consumer captures faults; it never throws here)
        FinalizeLastPart();
        // The first failure, as CompleteAsync awaits it, not an AggregateException.
        if (_compressionTasks.Count > 0) Task.WhenAll(_compressionTasks).GetAwaiter().GetResult();
        DeleteManifest();
        return new PstExportResult(_parts, Failures);
    }

    /// <summary>
    /// Awaitable counterpart to <see cref="Complete"/>: drains the queue, then finalizes the PST file(s)
    /// off the calling context. The final B-tree pack/write is a single non-interruptible operation, so
    /// <paramref name="cancellationToken"/> only takes effect before finalization begins. Call once.
    /// </summary>
    /// <remarks>
    /// Cancelled while the items still queued are written, the export is given up as by <see cref="DisposeAsync"/>:
    /// the writer finishes the item it is at, the rest is not written, and the file of the part being written is
    /// removed; then this throws an <see cref="OperationCanceledException"/>.
    /// </remarks>
    public async Task<PstExportResult> CompleteAsync(CancellationToken cancellationToken = default)
    {
        if (Interlocked.Exchange(ref _completed, 1) == 1)
            throw new InvalidOperationException("Complete() has already been called.");

        _queue.Close();
        try
        {
            await _consumerDone.Task.WaitAsync(cancellationToken).ConfigureAwait(false);   // drain
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            DropQueued(new OperationCanceledException("The export was cancelled before the checkpoint was reached.", cancellationToken));
            await _consumerDone.Task.ConfigureAwait(false); // the consumer captures faults; it never throws here
            Release();
            throw;
        }

        if (_fault != null || cancellationToken.IsCancellationRequested)
        {
            Release();
            RethrowFault();
            cancellationToken.ThrowIfCancellationRequested();
        }

        await Task.Run(FinalizeLastPart, CancellationToken.None).ConfigureAwait(false);
        if (_compressionTasks.Count > 0) await Task.WhenAll(_compressionTasks).ConfigureAwait(false);
        DeleteManifest();
        return new PstExportResult(_parts, Failures);
    }

    /// <summary>
    /// Closes the session. Without <see cref="Complete"/> before, the export is given up: the items still
    /// queued are not written, the file of the part that was being written is removed, and a file changed in
    /// place stays what it was. This waits only for the item the writer is at.
    /// </summary>
    public void Dispose()
    {
        if (!GiveUp()) return;
        _consumerDone.Task.GetAwaiter().GetResult();   // the consumer captures faults; it never throws here
        Release();
    }

    /// <summary>
    /// Closes the session as <see cref="Dispose"/> does, but waits for the item the writer is at without blocking the
    /// calling thread.
    /// </summary>
    public async ValueTask DisposeAsync()
    {
        if (!GiveUp()) return;
        await _consumerDone.Task.ConfigureAwait(false); // the consumer captures faults; it never throws here
        Release();
    }

    // Abandoned without Complete(): stop the consumer without finalizing the part. What was written of it is no PST
    // and is removed; a file changed in place stays what it was. So what is still queued is not written first: the
    // writer finishes the item it is at, and no more. False when the session was completed or given up before.
    private bool GiveUp()
    {
        if (Interlocked.CompareExchange(ref _completed, 1, 0) != 0) return false;
        DropQueued(new ObjectDisposedException(nameof(PstExportSession), "The session was disposed before the checkpoint was reached."));
        return true;
    }

    // What is still queued is not written; a checkpoint among it fails with `reason`.
    private void DropQueued(Exception reason)
    {
        foreach (var pending in _queue.CloseAndDrain())
            pending.Checkpoint?.TrySetException(reason);
    }

    // The manifest of a resumable export (see Resume): a first line that says what the file is, then a line per
    // finished part ("part", its number, the name of its file) and per role ("role", the kind, the folder path in
    // Base64). Written to a file beside it and moved over it, so a crash leaves the one before or the one after.
    private const string ManifestHeader = "OutlookPst resumable export 1";

    private static string ManifestPath(string path) => path + ".resume";

    private void SaveManifest()
    {
        string? file = _manifestFile;
        if (file == null) return;
        lock (_manifestLock)
        {
            var lines = new List<string> { ManifestHeader };
            foreach (var (index, name) in _manifestParts)
                lines.Add(FormattableString.Invariant($"part\t{index}\t{name}"));
            foreach (var (path, kind) in _specialFolders)
                lines.Add("role\t" + kind + "\t" + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(path)));
            // A fresh, unpredictably named temporary (owner-only on Unix), then an atomic move over the
            // manifest: a symbolic link planted at a guessable "{file}.tmp" can no longer have the write follow
            // it, and the move replaces the manifest itself without following a link planted there.
            string temporary = WriteToFreshTemp(file, lines);
            try { File.Move(temporary, file, overwrite: true); }
            catch { try { File.Delete(temporary); } catch (IOException) { } throw; }
        }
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
            using (var writer = new StreamWriter(stream, new System.Text.UTF8Encoding(false)))
                foreach (string line in lines) writer.WriteLine(line);
            return temp;
        }
    }

    private void DeleteManifest()
    {
        string? file = _manifestFile;
        if (file != null && File.Exists(file)) File.Delete(file);
    }

    // The parts and roles a manifest names; null where there is none, or the file is not one.
    private static (List<(int Index, string Name)> Parts, List<(string Path, SpecialFolder Kind)> Roles)? ReadManifest(string file)
    {
        if (!File.Exists(file)) return null;
        var lines = File.ReadAllLines(file);
        if (lines.Length == 0 || lines[0] != ManifestHeader) return null;
        var parts = new List<(int Index, string Name)>();
        var roles = new List<(string Path, SpecialFolder Kind)>();
        foreach (var line in lines.Skip(1))
        {
            var fields = line.Split('\t');
            if (fields.Length != 3) continue;
            if (fields[0] == "part" && int.TryParse(fields[1], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int index) && index > 0)
            {
                parts.Add((index, fields[2]));
            }
            else if (fields[0] == "role" && Enum.TryParse<SpecialFolder>(fields[1], out var kind))
            {
                try { roles.Add((System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(fields[2])), kind)); }
                catch (FormatException) { /* a line that is not ours is left alone */ }
            }
        }
        return (parts, roles);
    }
}
