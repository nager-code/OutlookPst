# OutlookPst

A .NET library for Outlook data files (PST, [MS-PST]) that runs without Outlook on Windows, macOS and Linux.
It is meant to read, write and change PST files, so that applications such as MailViewer and MailExporter share
one implementation instead of a reader from one project and a writer from another.

> **Status:** early development. Writing new PST files, reading PST and OST files of every format and copying a PST
> with messages and folders left out and added work and are tested, also against real mailboxes. MailViewer reads
> and writes its PST files with OutlookPst and removes duplicates by copying, so calendars, contacts, tasks and notes
> stay; MailExporter adds new mails to its PST by copying it instead of writing it anew. Changing files in place is
> next, see the [roadmap](docs/roadmap.md).

## Packages

| Package | Purpose | Dependencies |
|---|---|---|
| `OutlookPst` | The PST format: node database, heaps, tables, property contexts, the message store | none |
| `OutlookPst.Eml` | Turns MIME mails (`.eml`) into PST messages | MimeKit.Core |
| `OutlookPst.Pim` | Turns vCard contacts and iCalendar events and to-dos into PST items | none |

All packages target .NET 10 and work in trimmed and Native AOT applications: they are built with the trimming and
AOT analyzers, and CI publishes and runs a Native AOT program that uses them.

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
`PstReadOptions.VerifyChecksums` is turned off, which lets more of a damaged file be read.

## Updating a PST

A PST is updated by copying it: everything in it is taken over as it is, block by block, apart from what is left out,
and new items are added on the way. Only the folders that change get new tables. The copy is written to another file,
which replaces the original once it is complete.

```csharp
using OutlookPst;
using OutlookPst.Messaging;

using (var source = PstFile.Open("mailbox.pst"))
{
    var options = new PstCopyOptions();
    foreach (var duplicate in FindDuplicates(source)) // the PstMessageSummary.Nid of each message to drop
        options.LeaveOut.Add(duplicate);

    using var session = PstExportSession.CreateCopy(source, "mailbox.new.pst", options);
    session.AddMessage("Inbox", newMail); // folders are found by their names in the source
    session.Complete();
}
File.Replace("mailbox.new.pst", "mailbox.pst", "mailbox.bak.pst");
```

`PstCopyOptions` also takes a `Progress` reporter (nodes copied of all nodes), a `CancellationToken` and a
`DamagedMessage` callback: with it set, a message that cannot be read is left out as if it had been named in
`LeaveOut` and reported, instead of failing the copy.

Only Unicode PST files (Outlook 2003 and later) can be copied; ANSI files and OST files are refused with a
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
and test files of [java-libpst](https://github.com/rjohnsondev/java-libpst), among them an OST with 4K pages. They
are downloaded on first use (about 400 MB), checked against their SHA-256 and kept in `.testdata/`, which is not
part of the repository. `OUTLOOKPST_TESTDATA` names another folder for them; with `OUTLOOKPST_SKIP_DOWNLOADS=1`
the tests that need a missing file are skipped. `OUTLOOKPST_DAMAGE_FACTOR` multiplies the number of randomly
damaged files the tests read.

## License

MIT, see [LICENSE](LICENSE). The writer started from [PST Builder](https://github.com/duplicati/PST-Builder) (MIT);
see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

[MS-PST]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/
