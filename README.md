# OutlookPst

A .NET library for Outlook data files (PST, [MS-PST]) that runs without Outlook on Windows, macOS and Linux.
It is meant to read, write and change PST files, so that applications such as MailViewer and MailExporter share
one implementation instead of a reader from one project and a writer from another.

> **Status:** early development. Writing new PST files, reading PST and OST files of every format, copying a PST
> with messages and folders left out and added, and changing a PST in place (moving, renaming, marking as read,
> changing properties, deleting and adding) work and are tested, also against real mailboxes. MailViewer reads and
> writes its PST files with OutlookPst and removes duplicates without losing calendars, contacts, tasks and notes;
> MailExporter adds new mails to its PST in place. Next is wider validation, see the [roadmap](docs/roadmap.md).

## Packages

| Package | Purpose | Dependencies |
|---|---|---|
| `OutlookPst` | The PST format: node database, heaps, tables, property contexts, the message store; reports on files | none |
| `OutlookPst.Eml` | Turns MIME mails (`.eml`) into PST messages | MimeKit.Core |
| `OutlookPst.Pim` | Turns vCard contacts and iCalendar events and to-dos into PST items | none |

All packages target .NET 10 and work in trimmed and Native AOT applications: they are built with the trimming and
AOT analyzers, and CI publishes and runs a Native AOT program that uses them.

Releases are published to the GitHub Packages feed of nager-code and listed under *Packages* of this repository:
a tag `v1.2.0` publishes version 1.2.0 of all three. GitHub Packages asks for a token even for public packages, so
add the feed once with a personal access token (classic) that has the `read:packages` scope:

```sh
dotnet nuget add source https://nuget.pkg.github.com/nager-code/index.json --name nager-code \
  --username <GitHub user> --password <token> --store-password-in-clear-text
dotnet add package OutlookPst
```

On Windows the token can be stored encrypted by leaving out `--store-password-in-clear-text`.

## Writing a PST

Compose a small store in memory and write it in one call:

```csharp
using OutlookPst;
using OutlookPst.Messaging;

Pst.Write("out.pst", top =>
{
    var inbox = top.AddFolder("Inbox");
    inbox.SpecialFolder = SpecialFolder.Inbox;
    inbox.AddMessage(new MessageItem { Subject = "Hello", Body = "Hi there", SenderName = "Alice", SenderEmail = "alice@example.com" });
});
```

Large exports stream: items are written as they are added, from any number of threads, and only a little per item
is kept in memory. A file that would grow past the size Outlook accepts continues in `name-002.pst` and so on.

```csharp
using OutlookPst.Eml;

using var session = Pst.Create("mailbox.pst", "Mailbox of Alice");
session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
foreach (var file in Directory.EnumerateFiles("mails", "*.eml"))
    session.AddEmlFile("Inbox", file);
var result = session.Complete();   // result.Parts: the files written; result.Failures: items left out
```

## Reading a PST or OST

`PstFile` opens ANSI, Unicode and 4K files (OST of Outlook 2013 and later), with any block encoding. It reads what
it is asked for: nodes and blocks are looked up in the B-trees of the file when they are needed, and large values
can be read as streams. A `PstFile` may be read from any number of threads at once.

```csharp
using OutlookPst;
using OutlookPst.Messaging;

using var pst = PstFile.Open("mailbox.pst");
var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;

// A folder lists its messages from its contents table: subject, sender, dates, flags, without opening them.
foreach (var summary in inbox.EnumerateMessages())
{
    Console.WriteLine($"{summary.ReceivedTime:u}  {summary.SenderName}  {summary.Subject}");

    var message = summary.Open();
    foreach (var recipient in message.GetRecipients())
        Console.WriteLine($"  {recipient.Type}: {recipient.DisplayName} <{recipient.SmtpAddress ?? recipient.EmailAddress}>");
    var html = message.GetBodyHtml();   // also the HTML an RTF body holds; GetBodyText, GetBodyRtf likewise
    foreach (var attachment in message.GetAttachments())
    {
        if (attachment.IsMessage) Console.WriteLine($"  attached mail: {attachment.OpenMessage().Subject}");
        else using (var content = attachment.OpenRead()) { /* attachment.FileName, content.Length … */ }
    }
}

// The folder tree as Outlook shows it, from the top of the mailbox (an OST may not name one: use the root).
var top = pst.Store.IpmSubtree ?? pst.Store.RootFolder;
foreach (var folder in top.GetFolders())
    Console.WriteLine($"{folder.Name} ({folder.ContentCount}, {folder.SpecialFolder})");
```

Below folders and messages, the layers of [MS-PST] are public too: `pst.Nodes` finds nodes and blocks,
`ReadPropertyContext` and `ReadTableContext` read the LTP structures of any node, and `pst.NamedProperties` maps
named properties to their IDs in the file. Every folder, message and attachment gives its `PropertyContext` for the
properties the API does not name.

A damaged file is reported as `PstFormatException`, a value larger than `PstReadOptions.MaxValueLength` (256 MB by
default) as `PstValueTooLargeException`; both are `IOException`s. Checksums are verified unless
`PstReadOptions.VerifyChecksums` is turned off, which lets more of a damaged file be read. A walk down `GetFolders`
or `OpenMessage`, or up `Parent`, ends on a damaged file too: a folder listed below itself is left out, and a ring of
parents or messages attached in one another more than 100 deep are reported as damage.

## Reporting on a PST or OST

`PstReport` says what a file is and whether it is in order: what its header says, what it is made of, what it
holds, and what in it does not agree. It only reads the file, and reports a damaged file as far as it can be read.

```csharp
using OutlookPst.Inspection;

var report = PstReport.Create("mailbox.pst", new PstReportOptions { ComputeHash = true });

Console.WriteLine(report.Verdict);                     // Consistent, Anomalies or Damaged
Console.WriteLine(report.Content?.MessageCount);       // values: header, storage, content, each folder
foreach (var finding in report.Findings)               // the gravest first
    Console.WriteLine($"{finding.Severity} {finding.Code}: {finding.Message}\n  {finding.Meaning}");

Console.WriteLine(report);                             // the whole report as text
File.WriteAllText("report.json", report.ToJson());     // or as JSON
```

The values include the format, version and block encoding, the counters of the header (how many blocks the file
has ever had, how often it was changed), nodes and blocks by kind, the space in use and free, how much of the free
space still holds earlier data, the store's name, key and whether it has a password, folders with their counts and
sizes, messages by class, and the earliest and latest times.

The report checks the file against itself: every checksum and signature of the header, the pages and the blocks,
the order of the two B-trees, every reference from a node or a list to a block, the allocation maps against the
space the pages and blocks take (Unicode PST), and what the store, the folders and the messages say of each other.
Each finding names what it can come from. Among them are a block changed without its checksum, a block or page
that lies at another place than it was written for, a header older than the rest of the file, bytes after the end
of the file, space that is set aside and belongs to nothing, a message or folder that is in the file and that no
folder lists, and times that contradict each other.

A PST has checksums against accidents, not signatures against intent. A report without findings says that the file
agrees with itself, not that nobody changed it: a change made with Outlook, or with any tool that writes the format
correctly, leaves nothing to find. To prove that a file is unchanged, compare its hash with one taken earlier.

## Changing a PST

A PST is changed in place: messages and folders are moved, renamed, marked as read or unread, given or relieved of
properties, deleted and added, and everything else stays where it is in the file. Messages and folders are named by
their node IDs (`PstMessageSummary.Nid`, `PstFolder.Nid`), which stay the same from one opening to the next. A
message added to a folder goes to the end of the folder's list of messages, and one that leaves it gives its place
in the list to the last one: adding, deleting, moving and marking as read take a few blocks each, however many
messages the folder has, and the file does not grow with every change. The list is therefore not in the order in
which the messages came; sort by `ReceivedTime` where the order matters.

```csharp
using OutlookPst;
using OutlookPst.Ltp;
using OutlookPst.Messaging;

var options = new PstUpdateOptions();
using (var pst = PstFile.Open("mailbox.pst"))
{
    var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;
    var archive = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Archive");
    foreach (var mail in inbox.EnumerateMessages())
    {
        if (IsDuplicate(mail)) options.LeaveOut.Add(mail.Nid);          // deleted
        else if (IsOld(mail)) options.Move(mail.Nid, archive.Nid);     // moved, with its attachments
        else if (!mail.IsRead) options.MarkAsRead(mail.Nid);            // the folder counts anew
        else options.SetProperty(mail.Nid, Property.Unicode(PropertyTags.Subject, "[Seen] " + mail.Subject));
    }
    options.RenameFolder(archive.Nid, "Archive 2026");
}

using var session = PstExportSession.Update("mailbox.pst", options);
session.AddMessage("Inbox", newMail); // folders are found by their names
session.Complete();                    // the change goes into the file here
```

Nothing the file uses is written over: what changes goes to space that is free, and `Complete` switches the file
over to it by writing its header last, waiting for the disk after each step. If the process or the machine stops
before that, the file is what it was; a session disposed without `Complete` leaves it so as well. Once the header is
written the change is made, and `Complete` does not report a failure after that. The allocation maps that Outlook
leaves marked as not valid are rebuilt. Maps marked as valid are checked against the B-trees first: space a wrong map
calls free is not taken, and the file is left with its maps marked as not valid, for Outlook or the next change to
make anew. The file is open for writing for the whole session, so Outlook
must not have it open; other readers can read it, and see it as it was until they open it again. On Windows a second
session that wants to change the file is refused while the first has it open. On Linux and macOS nothing refuses it:
make sure there that only one process changes a file at a time.

A change in place trusts the reference counts of the file's blocks, which decide when a block is no longer used. A
damaged file, or one another program wrote, can count too few, and a change can then give up a block that another
message still uses. For files of unknown origin, or ones `PstReport` finds wrong counts in, set
`PstUpdateOptions.VerifyReferenceCounts`: the references are counted before the change, which takes less than a
second and about 20 MB for the 357 MB Enron mailbox, and counts that are too low are put right in the file with
the change.

A copy does the same changes into a new file, with `PstCopyOptions`, which also takes a `Progress` reporter and a
`DamagedMessage` callback: a copy reads every message, so it can leave out one it cannot read, and it compacts the
file, which a change in place does not (space given up is reused by later changes). The copy goes to another file
than the source: a path that leads to the source, also through a link, is refused, and the file of the copy is opened
for the session alone before anything in it is replaced, so that the source cannot be cut while it is read under a
second name (a hard link, a short name, a folder reached twice).

```csharp
using (var source = PstFile.Open("mailbox.pst"))
{
    var options = new PstCopyOptions();
    foreach (var duplicate in FindDuplicates(source))
        options.LeaveOut.Add(duplicate);
    using var session = PstExportSession.CreateCopy(source, "mailbox.new.pst", options);
    session.Complete();
}
File.Replace("mailbox.new.pst", "mailbox.pst", "mailbox.bak.pst");
```

Only Unicode PST files (Outlook 2003 and later) can be changed or copied; ANSI files and OST files are refused with a
`NotSupportedException` before anything is written.

## Design

* **Layers as in the specification.** `Ndb` (nodes and blocks), `Ltp` (heaps, B-trees on heaps, property and table
  contexts) and `Messaging` (store, folders, messages) follow the layers of [MS-PST], so each piece can be checked
  against the chapter that defines it. See [architecture](docs/architecture.md).
* **Bounded memory.** Message content goes to disk as it arrives; the reader loads nodes on demand.
* **Untrusted input.** PST files come from anywhere. The reader checks every size, offset, count and depth before
  it uses it, and is tested with damaged and prepared files.
* **No reflection, no `dynamic`, no runtime code generation**, so trimming and Native AOT keep working.
* **All or nothing.** Changes to an existing file are to be committed in one step, so that a crash leaves either the
  old or the new state of the file, never a mix of both.

## Building and testing

```bash
dotnet build OutlookPst.slnx -c Release
```

```bash
dotnet run --project tests/OutlookPst.Tests -c Release
```

The tests read every written file back with [XstReader](https://github.com/iluvadev/XstReader), a reader that
shares no code with OutlookPst. The reader is compared with XstReader on files written by OutlookPst and on real
Outlook files: mailboxes of the public [Enron PST corpus](https://huggingface.co/datasets/intellekthq/enron-ferc-pst)
and the files other projects test with: those of [java-libpst](https://github.com/rjohnsondev/java-libpst), among
them an OST with 4K pages and a PST with a password, those of the
[PST File Format SDK](https://github.com/enrondata/pstsdk), among them two in the old ANSI format, and those of
[Apache Tika](https://github.com/apache/tika), with bodies in HTML, rich text and plain text. They
are downloaded on first use (about 400 MB), checked against their SHA-256 and kept in `.testdata/`, which is not
part of the repository. `OUTLOOKPST_TESTDATA` names another folder for them; with `OUTLOOKPST_SKIP_DOWNLOADS=1`
the tests that need a missing file are skipped. `OUTLOOKPST_DAMAGE_FACTOR` multiplies the number of randomly
damaged files the tests read.

## License

MIT, see [LICENSE](LICENSE). The writer started from [PST Builder](https://github.com/duplicati/PST-Builder) (MIT);
see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

[MS-PST]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/
