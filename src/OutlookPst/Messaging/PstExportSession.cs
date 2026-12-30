using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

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
/// Even a plain <see cref="Create(string, PstExportOptions)"/> (single-file) export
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
/// <para><b>Compression.</b> With <see cref="PstExportOptions.Compress"/> each part of an export to files is
/// zipped into a sibling <c>.pst.zip</c> the moment it closes, on a background task — the writer moves
/// straight on to the next part without waiting. The raw <c>.pst</c> is deleted only once its archive
/// is fully written, so nothing is ever lost to a crash mid-compression. <see cref="Complete"/> /
/// <see cref="CompleteAsync"/> wait for any still-running compression before returning; a
/// <see cref="PstPart.WhenReady"/> task is available per part if you need to know sooner. A zipped
/// part must be extracted before Outlook (or any other PST reader) can open it.</para>
/// </summary>
public sealed class PstExportSession : IDisposable, IAsyncDisposable
{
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
    private volatile int _maxRowsInMemory = FolderListings.DefaultMaxRowsInMemory;

    /// <summary>The items that could not be written so far and were left out.</summary>
    public IReadOnlyList<ExportItemError> Failures
    {
        get { lock (_failures) return [.. _failures]; }
    }
    private readonly List<ExportItemError> _failures = [];
    private readonly ExportOutput _output;                   // where the parts go
    private readonly ExportManifest? _manifest;              // of a resumable export
    private readonly bool _compress;
    private readonly SemaphoreSlim _compressionGate = new(1, 1); // one zip job at a time
    private readonly List<Task> _compressionTasks = [];
    private readonly string _displayName;
    private readonly WorkQueue<ExportWork> _queue;             // bounded → backpressure (sync + async)
    // The single ordered writer runs on a thread of its own and completes this when it has stopped.
    private readonly TaskCompletionSource<bool> _consumerDone = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly List<PstPart> _parts = [];
    private readonly IProgress<ExportProgress>? _progress;   // optional progress sink
    private readonly int _progressInterval;                  // report every N items
    private readonly bool _supportsCheckpoint;               // true when parts get distinct file names
    private readonly long _rollThreshold;                    // a part stays below this many bytes
    private readonly int _regionLimit;                       // the regions the items of a part may fill

    // Default size an unsplit file-backed export keeps a part below before it rolls into the next numbered part.
    // No part may grow past the regions the items of a file may fill (PstConstants.MaxSingleFileBytes); completing
    // it may take some more, and it stays below the size at which Outlook warns that a data file is nearly full.
    private const long DefaultAutoRollBytes = 44L * 1024 * 1024 * 1024;

    private volatile ExportPart _part;                       // the part being written, or the last one
    private long _itemsWritten;
    private long _bytesInFinishedParts;
    private long _bytesInLastFinishedPart;
    // The standard-folder roles handed out so far, which every later part repeats.
    private readonly List<(string Path, SpecialFolder Kind)> _roles = [];
    // The folders of the file copied or changed that a path may start at (FolderPath.FromNid), with the paths they
    // have there, by which later parts, new stores, find them. Never changed after the constructor.
    private readonly Dictionary<uint, string> _sourceFolderPaths = [];
    private volatile Exception? _fault;
    private int _completed;

    // `partSize` is the size a part stays below, 0 for the default; `firstPart` the number of the first part written.
    private PstExportSession(ExportOutput output, PstExportOptions options, long partSize = 0, bool supportsCheckpoint = false,
        ExportManifest? manifest = null, int firstPart = 1, int regionLimit = PstConstants.MaxAMapRegions)
    {
        _output = output;
        _manifest = manifest;
        _compress = options.Compress;
        _displayName = options.StoreDisplayName;
        _progress = options.Progress;
        _progressInterval = Math.Max(1, options.ProgressInterval);
        _supportsCheckpoint = supportsCheckpoint;
        // A part stays below the caller's split size if given, otherwise below the default, and never grows past the
        // regions the items of a file may fill. A caller-owned output stream can't roll; the writer refuses what
        // does not fit in it.
        _regionLimit = regionLimit;
        _rollThreshold = Math.Min(partSize > 0 ? partSize : DefaultAutoRollBytes, (long)regionLimit * PstConstants.AMapSpan);
        _part = output.Begin(firstPart, SettingsOfStore);
        try
        {
            if (_part.Store is ChangedStoreWriter store)
            {
                // A copy is named as its source unless told otherwise, and later parts are new stores that get
                // the roles of the source as the first part has them.
                _displayName = store.DisplayName;
                _roles.AddRange(store.RolePathsOfSource());
                _sourceFolderPaths = store.Folders.PathsOfSource();
            }
            // Only now is the export the one at its place: it takes over nothing of an earlier one there.
            manifest?.Save();
        }
        catch
        {
            _part.GiveUp();
            throw;
        }
        _queue = new WorkQueue<ExportWork>(options.QueueCapacity);
        // The consumer does synchronous, potentially long block writes and waits for items without the thread
        // pool, so producers that block pool threads on a full queue cannot starve it.
        new Thread(ConsumeLoop) { IsBackground = true, Name = "OutlookPst writer" }.Start();
    }

    /// <summary>Creates a session that writes a PST file at <paramref name="path"/>. Stays a single
    /// file for ordinary exports; if the data would exceed the writer's ~47 GB single-file limit it
    /// rolls into numbered parts (<paramref name="path"/>, "name-002.ext", …) automatically rather than
    /// failing.</summary>
    public static PstExportSession Create(string path, PstExportOptions? options = null) =>
        new(FilesAt(path), options ?? PstExportOptions.Default);

    // Test seam: a file-backed session that rolls at a caller-chosen (small) size, or whose files may fill fewer
    // regions, so the auto-roll behavior can be exercised without generating multiple gigabytes.
    internal static PstExportSession CreateWithAutoRoll(string path, long autoRollBytes, PstExportOptions? options = null,
        int regionLimit = PstConstants.MaxAMapRegions) =>
        new(FilesAt(path), options ?? PstExportOptions.Default, partSize: autoRollBytes, regionLimit: regionLimit);

    // Test seam: a session over outputs the test makes, which it owns as it owns the files it makes itself.
    internal static PstExportSession CreateOver(Func<int, PstOutputStream> openOutput, Func<int, string> partName) =>
        new(new FilesOutput(openOutput, partName), PstExportOptions.Default);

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
    /// is a new store, as with <see cref="Create(string, PstExportOptions)"/>; the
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
    public static PstExportSession CreateCopy(PstFile source, string path, PstCopyOptions? options = null) =>
        CreateCopyWithRegionLimit(source, path, options, PstConstants.MaxAMapRegions);

    // Test seam: a copy whose files may fill fewer regions.
    internal static PstExportSession CreateCopyWithRegionLimit(PstFile source, string path, PstCopyOptions? options, int regionLimit)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(path);
        // Writing the copy over the file it is read from would destroy both. A file can have more than one name: a
        // path through a link, a second link to it, a short name, a folder mounted twice. Names that differ only in
        // links are refused here; for the others, PartFiles.OpenForCopy cannot take the file while the source has it open.
        if (source.FilePath is { } sourcePath && PartFiles.SamePath(sourcePath, path))
            throw new ArgumentException("The copy has to be written to another file than the one it is made from.", nameof(path));
        var files = new PartFiles(path);
        var output = new FilesOutput(files.OpenForCopy, files.NameOf, (stream, settings) => StoreWriter.Copy(stream, source, options, settings));
        return new PstExportSession(output, ExportOptionsOf(options), regionLimit: regionLimit);
    }

    // How the items added to a copy, or to a file changed in place, are written.
    private static PstExportOptions ExportOptionsOf(PstChangeOptions? options) => new()
    {
        StoreDisplayName = options?.StoreDisplayName ?? string.Empty,
        QueueCapacity = options?.QueueCapacity ?? PstExportOptions.DefaultQueueCapacity,
        Progress = options?.ItemProgress,
        ProgressInterval = options?.ItemProgressInterval ?? PstExportOptions.DefaultProgressInterval,
    };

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
    public static PstExportSession Update(string path, PstUpdateOptions? options = null) =>
        Update(path, options, handle => new UpdateTarget(handle, ownsHandle: false));

    // Test seam: the tests put a target in place that stops writing at a chosen point, as a crash would.
    internal static PstExportSession Update(string path, PstUpdateOptions? options, Func<SafeFileHandle, UpdateTarget> openTarget)
    {
        ArgumentNullException.ThrowIfNull(path);
        string file = Path.GetFullPath(path);
        bool verify = options?.VerifyReferenceCounts ?? false;
        return new PstExportSession(new InPlaceOutput(() => InPlaceFile.Open(file, openTarget, verify), options), ExportOptionsOf(options));
    }

    /// <summary>
    /// Creates a session that writes the PST to <paramref name="output"/>, which has to be writable, seekable and
    /// empty. The caller keeps the stream: it is neither closed nor removed, also when the export fails, and the
    /// export does not roll into parts.
    /// </summary>
    /// <exception cref="ArgumentException">
    /// <paramref name="output"/> cannot be written or cannot seek, or <paramref name="options"/> asks to compress it.
    /// </exception>
    public static PstExportSession Create(Stream output, PstExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        options ??= PstExportOptions.Default;
        if (options.Compress)
            throw new ArgumentException("Only an export to files can be compressed, not one to a stream of the caller.", nameof(options));
        return new PstExportSession(new StreamOutput(new PstOutputStream(output, leaveOpen: true)), options);
    }

    /// <summary>
    /// Creates a split export: the first file is <paramref name="path"/>, then "name-002.ext",
    /// "name-003.ext", … A new file is started before an item that would take the current one past
    /// <paramref name="maxBytesPerFile"/> once it is completed, so every file stays below it, except one that holds
    /// a single item larger than that. A threshold above the size a PST may grow to (about 47 GB) counts as that.
    /// </summary>
    public static PstExportSession CreateSplit(string path, long maxBytesPerFile, PstExportOptions? options = null)
    {
        CheckSizeLimit(maxBytesPerFile, optional: false);
        return new PstExportSession(FilesAt(path), options ?? PstExportOptions.Default, maxBytesPerFile, supportsCheckpoint: true);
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
    public static PstExportSession CreateResumable(string path, long maxBytesPerFile = 0, PstExportOptions? options = null)
    {
        CheckSizeLimit(maxBytesPerFile, optional: true);
        // A new export takes over neither the parts nor the roles of an earlier one at the same place.
        return new PstExportSession(FilesAt(path), options ?? PstExportOptions.Default, maxBytesPerFile, supportsCheckpoint: true,
            new ExportManifest(path));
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
    public static PstExportSession Resume(string path, long maxBytesPerFile = 0, PstExportOptions? options = null)
    {
        CheckSizeLimit(maxBytesPerFile, optional: true);
        var manifest = ExportManifest.Read(path) ?? new ExportManifest(path, new PartFiles(path).ScanFinished());
        int next = manifest.Parts.Count == 0 ? 1 : manifest.Parts.Max(p => p.Index) + 1;
        var roles = manifest.Roles.ToList();
        var session = new PstExportSession(FilesAt(path), options ?? PstExportOptions.Default, maxBytesPerFile, supportsCheckpoint: true,
            manifest, firstPart: next);
        foreach (var (folderPath, kind) in roles)
            session.SetSpecialFolder(folderPath, kind);
        return session;
    }

    // The parts of an export as new files at a path.
    private static FilesOutput FilesAt(string path)
    {
        var files = new PartFiles(path);
        return new FilesOutput(files.Open, files.NameOf);
    }

    // A size limit for the parts has room for more than the head of a file; 0, where it is optional, is no limit.
    private static void CheckSizeLimit(long maxBytesPerFile, bool optional)
    {
        if ((maxBytesPerFile != 0 || !optional) && maxBytesPerFile <= PstConstants.FirstAMapOffset)
            throw new ArgumentOutOfRangeException(nameof(maxBytesPerFile), maxBytesPerFile,
                $"A part has to be allowed more than the {PstConstants.FirstAMapOffset} bytes before the first allocation map of a file.");
    }

    /// <summary>
    /// Bytes written to the current part so far (lags queued-but-unwritten items). It starts again
    /// from zero whenever the export rolls over into a new part, so it does not say how much has been
    /// exported in all; <see cref="TotalBytesWritten"/> does.
    /// </summary>
    public long Position => _part.Position;

    /// <summary>
    /// Bytes written to all parts so far, the finished ones and the current one (lags
    /// queued-but-unwritten items). Use this to stop adding content at a size.
    /// </summary>
    public long TotalBytesWritten
    {
        get
        {
            var part = _part;
            return Interlocked.Read(ref _bytesInFinishedParts) + (part.IsOpen ? part.Position : 0);
        }
    }

    // ----- sync producers (block on backpressure) -----

    /// <summary>Queues a fully-built message into <paramref name="folderPath"/>. Thread-safe; blocks if the queue is full.</summary>
    public void AddMessage(string folderPath, MessageItem item, string? containerClass = null)
    {
        ArgumentNullException.ThrowIfNull(item);
        Enqueue(new ExportWork.AddItem(folderPath, item, containerClass), folderPath);
    }

    /// <summary>
    /// Queues a contact, an appointment, a task, a note, a distribution list or an item of the caller's own type. A
    /// new folder becomes one for such items (<see cref="IPstItem.ContainerClass"/>). Thread-safe; blocks if the queue
    /// is full.
    /// </summary>
    public void Add(string folderPath, IPstItem item)
    {
        ArgumentNullException.ThrowIfNull(item);
        AddMessage(folderPath, item.ToMessageItem(), item.ContainerClass);
    }

    /// <summary>
    /// Pre-creates a folder and sets its container class. A folder that exists keeps its class when it has one, holds
    /// items, has a role or is a folder of the file copied or changed; so does Deleted Items. Thread-safe.
    /// </summary>
    public void EnsureFolder(string folderPath, string? containerClass = null) =>
        Enqueue(new ExportWork.EnsureFolder(folderPath, containerClass), folderPath);

    /// <summary>
    /// Gives the folder at <paramref name="folderPath"/> the role of one of Outlook's standard folders
    /// (creating the folder if needed), in this part and in every later one. Thread-safe.
    /// </summary>
    public void SetSpecialFolder(string folderPath, SpecialFolder kind) =>
        Enqueue(new ExportWork.AssignRole(folderPath, kind), folderPath);

    // ----- async producers (await backpressure; cancellable) -----

    /// <summary>Awaitable counterpart to <see cref="SetSpecialFolder"/>. Thread-safe.</summary>
    public Task SetSpecialFolderAsync(string folderPath, SpecialFolder kind, CancellationToken cancellationToken = default) =>
        EnqueueAsync(new ExportWork.AssignRole(folderPath, kind), folderPath, cancellationToken);

    /// <summary>Awaitably queues a message, awaiting free queue space instead of blocking. Thread-safe.</summary>
    public Task AddMessageAsync(string folderPath, MessageItem item, string? containerClass = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(item);
        return EnqueueAsync(new ExportWork.AddItem(folderPath, item, containerClass), folderPath, cancellationToken);
    }

    /// <summary>Awaitable counterpart to <see cref="Add"/>, awaiting free queue space instead of blocking. Thread-safe.</summary>
    public Task AddAsync(string folderPath, IPstItem item, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(item);
        return AddMessageAsync(folderPath, item.ToMessageItem(), item.ContainerClass, cancellationToken);
    }

    /// <summary>Awaitably pre-creates a folder and sets its container class. Thread-safe.</summary>
    public Task EnsureFolderAsync(string folderPath, string? containerClass = null, CancellationToken cancellationToken = default) =>
        EnqueueAsync(new ExportWork.EnsureFolder(folderPath, containerClass), folderPath, cancellationToken);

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
        Enqueue(new ExportWork.Checkpoint(barrier));
        // Waiting on the task blocks this thread only; the writer completes it from its own thread.
        return barrier.Task.GetAwaiter().GetResult();
    }

    /// <summary>Awaitable counterpart to <see cref="Checkpoint"/>. The token guards the enqueue only;
    /// once the barrier is accepted, the checkpoint runs to completion.</summary>
    public async Task<PstPart?> CheckpointAsync(CancellationToken cancellationToken = default)
    {
        var barrier = NewCheckpointBarrier();
        await EnqueueAsync(new ExportWork.Checkpoint(barrier), null, cancellationToken).ConfigureAwait(false);
        return await barrier.Task.ConfigureAwait(false);
    }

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
    private void Enqueue(ExportWork work, string? folderPath = null)
    {
        CheckFolder(folderPath);
        ThrowIfStopped(work);
        if (!_queue.TryAdd(work)) ThrowRefused(work);
    }

    // Not async itself, so that a folder path that names no folder throws here and not in the task.
    private Task EnqueueAsync(ExportWork work, string? folderPath, CancellationToken cancellationToken)
    {
        CheckFolder(folderPath);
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

    private async Task EnqueueCoreAsync(ExportWork work, CancellationToken cancellationToken)
    {
        ThrowIfStopped(work);
        if (!await _queue.TryAddAsync(work, cancellationToken).ConfigureAwait(false)) ThrowRefused(work);
        ThrowIfStopped(work);
    }

    private void ThrowRefused(ExportWork work)
    {
        ThrowIfStopped(work);
        throw new InvalidOperationException("Cannot add items after Complete().");
    }

    // A checkpoint waits for the work of the export, an item only hands work over: see "Errors" above.
    private void ThrowIfStopped(ExportWork work)
    {
        if (work is ExportWork.Checkpoint) RethrowFault();
        ThrowIfFaulted();
    }

    private void ConsumeLoop()
    {
        try
        {
            while (_queue.TryTake(out var work))
            {
                switch (work)
                {
                    case ExportWork.AddItem add: Write(add); break;
                    case ExportWork.EnsureFolder ensure: MakeFolder(ensure); break;
                    case ExportWork.AssignRole role: AssignRole(role); break;
                    case ExportWork.Checkpoint checkpoint: SealPart(checkpoint); break;
                    default: throw new UnreachableException($"There is no work of the kind {work.GetType().Name}.");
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

    private void Write(ExportWork.AddItem work)
    {
        var item = work.Item;
        // A part is sealed only when another item comes that would take it past the threshold once it is completed,
        // so the last part is never left empty. An item that does not fit in an empty part either is written to it
        // all the same: the part then grows past a threshold set by the caller, or, past the size the items of a
        // file may fill, the writer refuses the item.
        if (_output.CanRoll && (_part.Items > 0 || _part.HoldsSource)
            && _part.Position + _part.Store.BytesToComplete() + StoreSize.OfItem(item) > _rollThreshold)
            RollToNextPart();

        ApplySettings();
        var store = _part.Store;
        var folder = store.Folders.Get(PathInPart(work.FolderPath), work.ContainerClass, create: store.CreatesMissingFolders);
        if (folder == null)
        {
            var missing = NoFolderAt(work.FolderPath);
            if (StopOnItemError) throw missing;
            AddFailure(work, missing);
            return;
        }

        try
        {
            store.AddMessage(folder, item);
        }
        catch (Exception ex) when (!StopOnItemError && !store.IsDamaged)
        {
            // The store undid what it had written of the item, so the export can go on.
            AddFailure(work, ex);
            return;
        }
        _itemsWritten++;
        _part.Items++;
        if (_progress != null && _itemsWritten % _progressInterval == 0)
            Report(new ExportProgress(_itemsWritten, _part.Position, _part.Index, false));
    }

    private static ArgumentException NoFolderAt(string folderPath) => new(
        $"The file has no folder at '{FolderPath.Describe(folderPath)}', and the change makes no folder for an item (PstUpdateOptions.CreateMissingFolders).",
        nameof(folderPath));

    private void AddFailure(ExportWork.AddItem work, Exception error)
    {
        lock (_failures)
            _failures.Add(new ExportItemError(work.FolderPath, work.Item.Subject, work.Item.MessageClass, error, work.Item.Tag));
    }

    private void MakeFolder(ExportWork.EnsureFolder work)
    {
        ApplySettings();
        _part.Store.Folders.GetOrCreate(PathInPart(work.FolderPath), work.ContainerClass);
        _part.HasFoldersAskedFor = true;
    }

    private void AssignRole(ExportWork.AssignRole work)
    {
        ApplySettings();
        string path = PathInPart(work.FolderPath);
        var folders = _part.Store.Folders;
        var folder = folders.GetOrCreate(path);
        folders.SetRole(folder, work.Kind);
        // Remembered so that every later part gives the same folder the same role: by the path it has now, as a path
        // that starts at a role or a node ID may lead elsewhere in a later part.
        string lasting = folders.PathOf(folder) ?? path;
        _roles.RemoveAll(r => r.Kind == work.Kind);
        _roles.Add((lasting, work.Kind));
        _manifest?.SetRole(lasting, work.Kind);
    }

    // Seals the current part, unless nothing new is there to make durable.
    private void SealPart(ExportWork.Checkpoint work)
    {
        try
        {
            work.Sealed.TrySetResult(_part.Items > 0 ? RollToNextPart() : null);
        }
        catch (Exception ex)
        {
            work.Sealed.TrySetException(ex);
            throw;
        }
    }

    private StoreSettings SettingsOfStore => new() { DisplayName = _displayName, RegionLimit = _regionLimit };

    // Done in the writer's thread for each piece of work, so that what the caller set counts for every part.
    private void ApplySettings()
    {
        _part.Store.Listings.SpoolDirectory = _spoolDirectory;
        _part.Store.Listings.MaxRowsInMemory = _maxRowsInMemory;
    }

    // The path of a folder in the current part. A later part is a new store, where a folder of the source is found by
    // the path it has there.
    private string PathInPart(string path)
    {
        if (_part.HoldsSource || !FolderPath.HasStart(path)) return path;
        FolderPath.Parse(path, out var start);
        return start.Kind == FolderPath.StartKind.Nid ? FolderPath.Rebase(_sourceFolderPaths[start.Nid.Value], path) : path;
    }

    // Finalizes the current store, closes its output, and (if enabled) kicks off background
    // compression before recording the durable part. Compression must only start once the file is
    // closed — the header/AMap patches in NdbWriter.Finalize() are still landing on disk up to that
    // point, so reading the file any earlier would race the last writes.
    private PstPart FinalizeCurrentPart()
    {
        var part = _part;
        var header = part.Complete();
        _bytesInLastFinishedPart = part.Position;
        Interlocked.Add(ref _bytesInFinishedParts, _bytesInLastFinishedPart);
        part.Close();
        string name = part.Name;
        Task ready = Task.CompletedTask;
        if (_compress)
        {
            name += ".zip";
            ready = Task.Run(() => PstPartCompressor.CompressAndReplaceAsync(part.Name, _compressionGate));
            _compressionTasks.Add(ready);
        }
        var finished = new PstPart(name, header, ready);
        _parts.Add(finished);
        _manifest?.AddPart(part.Index, Path.GetFileName(name));
        return finished;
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
                _part.GiveUp();
                Report(new ExportProgress(_itemsWritten, _bytesInLastFinishedPart, _part.Index - 1, true));
                return;
            }
            FinalizeCurrentPart();
        }
        catch
        {
            _part.GiveUp();
            throw;
        }
        Report(new ExportProgress(_itemsWritten, _part.Position, _part.Index, true));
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
    private bool LastPartIsEmpty => _part is { Index: > 1, Items: 0, HasFoldersAskedFor: false };

    // Seals the current part durably and opens the next; used by size-based splitting and Checkpoint. When the next
    // cannot be opened, the part before is whole and closed, and the last one: Complete() then says why the export
    // stopped, and Dispose() has nothing to do.
    private PstPart RollToNextPart()
    {
        var finished = FinalizeCurrentPart();
        var part = _output.Begin(_part.Index + 1, SettingsOfStore);
        _part = part;
        foreach (var (path, kind) in _roles)
            part.Store.Folders.SetRole(part.Store.Folders.GetOrCreate(path), kind);
        return finished;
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
        _manifest?.Delete();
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
            _part.GiveUp();
            throw;
        }

        if (_fault != null || cancellationToken.IsCancellationRequested)
        {
            _part.GiveUp();
            RethrowFault();
            cancellationToken.ThrowIfCancellationRequested();
        }

        await Task.Run(FinalizeLastPart, CancellationToken.None).ConfigureAwait(false);
        if (_compressionTasks.Count > 0) await Task.WhenAll(_compressionTasks).ConfigureAwait(false);
        _manifest?.Delete();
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
        _part.GiveUp();
    }

    /// <summary>
    /// Closes the session as <see cref="Dispose"/> does, but waits for the item the writer is at without blocking the
    /// calling thread.
    /// </summary>
    public async ValueTask DisposeAsync()
    {
        if (!GiveUp()) return;
        await _consumerDone.Task.ConfigureAwait(false); // the consumer captures faults; it never throws here
        _part.GiveUp();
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
        foreach (var checkpoint in _queue.CloseAndDrain().OfType<ExportWork.Checkpoint>())
            checkpoint.Sealed.TrySetException(reason);
    }
}
