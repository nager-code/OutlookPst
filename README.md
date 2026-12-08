# OutlookPst

A .NET library for Outlook data files (PST, [MS-PST]) that runs without Outlook on Windows, macOS and Linux.
It is meant to read, write and change PST files, so that applications such as MailViewer and MailExporter share
one implementation instead of a reader from one project and a writer from another.

> **Status:** early development. Writing new PST files works and is tested. Reading works at the level of nodes,
> property contexts and tables, for PST and OST files of every format; a reading API for folders and messages,
> lossless copying and changing existing files are being built, see the [roadmap](docs/roadmap.md).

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
using OutlookPst.Foundation;
using OutlookPst.Messaging;

using var pst = PstFile.Open("mailbox.pst");
var store = pst.ReadPropertyContext(Nid.MessageStore);
Console.WriteLine(store.Get(0x3001).GetString());   // PidTagDisplayName

// The folders below the root: the rows of its hierarchy table, one per folder.
foreach (var row in pst.ReadTableContext(new Nid(NidType.HierarchyTable, Nid.RootFolder.Index)).Rows)
    Console.WriteLine(pst.ReadPropertyContext(new Nid(row.RowId)).Get(0x3001).GetString());

// Named properties: the categories of a message are the string property "Keywords".
pst.NamedProperties.TryGetId(PropertyName.FromName(PropertySets.PublicStrings, "Keywords"), out ushort keywords);
```

This is the layer of [MS-PST] below folders and messages; a reading API for those follows (step 2 of the roadmap).

A damaged file is reported as `PstFormatException`, a value larger than `PstReadOptions.MaxValueLength` (256 MB by
default) as `PstValueTooLargeException`; both are `IOException`s. Checksums are verified unless
`PstReadOptions.VerifyChecksums` is turned off, which lets more of a damaged file be read.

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
