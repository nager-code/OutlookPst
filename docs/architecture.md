# Architecture

OutlookPst follows the three layers of the PST format as [MS-PST] defines them. Each layer only uses the one below
it, and each type names the section of the specification it implements, so the code can be checked against it.

```
 Messaging   store, folders, messages, recipients, attachments, named properties     MS-PST 2.4, MS-OXCMSG
 ─────────
 Ltp         heap on node (HN), B-tree on heap (BTH), property context (PC),         MS-PST 2.3
             table context (TC)
 ─────────
 Ndb         header, node B-tree (NBT), block B-tree (BBT), data and subnode trees,   MS-PST 2.2
             allocation maps, encoding, CRCs
 ─────────
 Foundation  identifiers (NID, BID, BREF, HID), constants, CRC, little-endian I/O
```

Public are the reading side of the lower layers (`PstFile`, `NdbReader`, `PropertyContext`, `TableContext` and the
identifiers), the messaging layer as callers use it (store, folders, messages, the item models and
`PstExportSession`), and the inspection. The writing side of every layer (`NdbWriter`, the builders, `StoreWriter`)
and the raw structures of the format (`PstHeader`, `Block`, the heap and its B-tree) are internal, so they can change
without breaking callers. `src/*/PublicAPI.*.txt` list the public API, and the build checks that the list and the
code agree.

## The writer

The writer streams a new file from front to back:

* `Ndb.NdbWriter` appends blocks as they are added and keeps only one small index entry per block and per node. At
  the end it writes the node and block B-trees page by page, fills in the allocation maps, flushes all of it to the
  disk and only then writes the header, so that a file cut short by a power loss has no header naming B-trees it
  does not hold. A part that is compressed is flushed to the disk as an archive before it takes its name and the
  part is deleted.
* `Ltp.PropertyContextBuilder`, `TableContextBuilder`, `HeapOnNodeBuilder` and `BthBuilder` turn properties and
  rows into heap blocks; values too large for the heap go into subnodes. `TableContextWriter` lays a table out row
  by row and hands the blocks of its heap and of its rows on as they fill. `LtpWriter` writes what they make as the
  blocks of a node.
* `Messaging.StoreWriter` writes a store, and is ready for messages from the moment there is one: `Create` begins a new
  store (`NewStoreWriter`, with the templates and system objects Outlook expects), `Copy` and `Update` one made from a
  file (see below). Each of its parts does one thing: `FolderTree` finds and makes folders by path and role,
  `MessageWriter` writes a message with its recipients and attachments, `FolderListings` keeps the rows that list the
  messages, `FolderTables` knows the columns and rows of the tables of a folder, and `StoreSize` what is still to be
  written at most. The rows wait in a temporary file until the file is completed and are then written row by row, so a
  folder with a million messages takes no more memory than a small one, the index entries aside.
* `Messaging.PstExportSession` puts a bounded queue in front of the store writer: any number of threads add items,
  and one writer thread of its own writes them in order. It splits the output into further files at a chosen size
  or before the limit Outlook accepts, and can seal a part as a complete file at a checkpoint. Where the parts go is
  not its affair: an `ExportOutput` begins each of them, in a file of its own, in a stream of the caller or in the
  file that is changed, and the `ExportPart` it gives knows how to end, completed or given up. `PartFiles` names and
  opens the files, and `ExportManifest` keeps the list of the finished parts that `Resume` goes on from.

The item models (`MessageItem`, `ContactItem`, `AppointmentItem`, `TaskItem`, `NoteItem`, `DistributionListItem`)
cover what Outlook needs to show and edit an item; `MessageItem.Properties` and `NamedProperties` take any further
property as it is. Every model but the message itself is an `IPstItem`: it says as which message it is stored and
what a folder made for such items holds. The five of this library derive from `PstItem`, which gives that message
the caller's mark and the dates of the item. Nothing below knows the models, so a further type needs no change there.

## The reader

The reader is written anew on the same foundation types, so reading and writing share one definition of every
structure. `PstFile.Open` reads the header and nothing else; every look-up reads what it needs.

* `Ndb.HeaderReader` tells the formats apart by `wVer`: ANSI (14, 15), Unicode (21 to 23) and Unicode 4K (36, the
  OST of Outlook 2013 and later). `Ndb.FormatLayout` holds what differs between them: page and block sizes, trailer
  layouts, the width of IDs, the split of heap IDs.
* `Ndb.NdbReader` finds nodes and blocks in the node and block B-trees page by page, with a small cache of recently
  read pages. `ReadBlock` checks the block trailer (size, ID, signature, CRC), inflates the zlib-compressed blocks of
  4K files and decodes the blocks of encoded files (`BlockCodec`: compressible and high encoding). `ReadData` follows
  XBLOCKs and XXBLOCKs and returns a `NodeData` that reads its blocks when they are asked for, also as a seekable
  stream. `Node` reads its subnode tree (SLBLOCKs, SIBLOCKs) the first time a subnode is asked for.
* `Ltp.HeapOnNode`, `BTreeOnHeap`, `PropertyContext` and `TableContext` read the LTP structures; `PropertyValue`
  gives typed values (`GetString`, `GetInt32`, `GetDateTime`, the multi-valued types, …), the raw bytes, or a
  stream for values kept in subnodes. A table keeps its rows in the heap or in a subnode, whose blocks are read when
  a row in them is asked for. Besides the tables of type 0x7C that [MS-PST] defines, the tables of type 0xAC are
  read, which Outlook writes for the contents of search folders and for tables with many columns; their layout
  follows the documentation of libpff, as [MS-PST] does not describe them.
* `Messaging.NamedPropertyMap` resolves named properties through the name-to-ID map of the file, in both directions.

On these layers, the `Messaging` namespace gives what an application works with:

* `PstStore` (from `PstFile.Store`) is the message store: its name, the root folder, the top of the folders a user
  sees (`IpmSubtree`) and the folders it names for a role (`GetSpecialFolder`: Sent Items, Deleted Items and the
  Outbox from the store, the Inbox from the receive folder table, the others from the root folder or the Inbox, as
  in [MS-OXOSFLD]). Entry IDs of the file are turned into node IDs with `TryGetNid`.
* `PstFolder` reads its subfolders from its hierarchy table and lists its messages from its contents table as
  `PstMessageSummary`: subject, sender, dates, size, flags, all from the row, without reading the message.
  `Open` reads the message itself.
* `PstMessage` reads its property context and, from its subnodes, the recipient table (`PstRecipient`) and the
  attachment table (`PstAttachment`, in the order the attachments were added, which is the order of their node
  IDs). An attachment's content is read as a stream or in one piece; an attached message is a `PstMessage` read
  from the attachment's subnodes. An address gives, besides the address it was sent to, the SMTP address an
  Exchange mailbox keeps next to its X.500 address (`SmtpAddress`).
* The bodies: `GetBodyText` (PidTagBody), `GetBodyHtml` (PidTagHtml, decoded with the message's code page) and
  `GetBodyRtf` (PidTagRtfCompressed). `Rtf.CompressedRtf` decompresses LZFu and takes the uncompressed form
  (MELA); `Rtf.RtfEncapsulation` takes back the HTML or the text an RTF body encapsulates ([MS-OXRTFEX]), which is
  what a message has that keeps its body only as RTF.
* `PstReadOptions.AnsiEncoding` decodes the 8-bit strings of ANSI files and of messages that do not name their
  code page; Windows-1252 by default.

Everything is read when it is asked for, and a folder or message whose data is damaged throws when it is read,
without keeping the others from being read: an application can list a folder and mark the one message that fails.
The tests compare what this API reads with what XstReader reads, for files OutlookPst wrote and for real mailboxes
(the Enron corpus and an OST): folders, messages, recipients, bodies in the format each message keeps, and
attachments with their bytes.

The file is untrusted input. Before the reader uses a size, offset, count or ID from the file, it checks it against
the file and the limits of the format: B-trees may be at most 32 levels deep and each level must be one below its
parent; a B-tree is enumerated with a record of the pages it has read, so a page reached twice is reported, as is a
B-tree on a heap that reaches an item twice; data trees have at most two levels, must add up to the size they
claim and may name a block or a list once, which is checked before they are read out; heap page maps must be
ordered and lie inside their block; a single value, a heap and the rows of a table are capped at
`PstReadOptions.MaxValueLength`; each name of the name-to-ID map is read once, and names that overlap are damage.
Damage is reported as `PstFormatException`, a value above the cap as `PstValueTooLargeException`. The tests read
thousands of randomly damaged files to the end and accept no other exception.

A damaged file can also lead a walk round in a ring: a hierarchy table can list the folder itself or a folder it
is in, the parents of folders can lead back to where they started, and a message can be attached in itself. So
`PstFolder.GetFolders` leaves out the folder and the folders it was reached through, `PstFolder.Parent` reports a
ring as damage, and `PstAttachment.OpenMessage` reads messages attached in one another to 100 deep, deeper than any
mail and than the writer goes (`PstConstants.MaxAttachedMessageDepth`, 64).

OutlookPst writes neither ANSI files nor encoded blocks, so the tests make them: `NdbRewriter` writes the node
database of a file anew in the other format or encoding, and both OutlookPst and XstReader must read the result as
they read the original.

## Copying a file

`PstExportSession.CreateCopy` (and `StoreWriter.Copy` below it) writes a new file that holds everything of
another one, apart from the messages and folders `PstCopyOptions.LeaveOut` names, and takes new items like any
export. This is how MailViewer removes duplicates and MailExporter adds new mails to the file it wrote before.
`ChangePlan` reads the source and holds the options against it first: what the file cannot take is refused there, with
nothing written, and what follows only carries the plan out (`ChangedStoreWriter`).

* **Nodes are copied, not understood.** `NodeCopier` reads the data blocks of a node and of its subnodes, checked
  and decoded, writes them again and builds the lists above them (XBLOCK, XXBLOCK, SLBLOCK, SIBLOCK) anew. What a
  node holds is not looked at, so every property survives, also those OutlookPst does not know: views, rules,
  categories, the named properties of other programs, calendars with their exceptions, contact photos. Nodes keep
  their IDs, so entry IDs and the references between objects stay valid. The free space of the source is left
  behind; the copy is compacted on the way.
* **Only what changes is written anew.** The folders are copied last, when it is known which of them changed. A
  folder that loses or gets messages gets a new contents table (the rows of the old one without those left out,
  then the rows of the new messages) and new counts; a folder that loses or gets subfolders, or whose subfolders'
  counts change, gets a new hierarchy table, with the rows of the old one. A search folder that lists a message left
  out gets a new search contents table. The tables of type 0xAC that Outlook writes for search folders are written
  as table contexts of type 0x7C, which hold up to 255 columns. Every other node, the associated contents (views)
  included, is copied.
* **The store stays the same store.** Its record key, and with it every entry ID, its name-to-ID map (new names are
  added after the old ones, which keep their IDs), its roles and its search folders are taken over. When a role
  moves to another folder, the store's properties, the root folder, the Inbox and the receive folder table are
  written anew. Folders left out are taken off the search activity list (node 0x201) and the search domain
  (node 0x261).
* **Most of the work is done before `CreateCopy` returns**: the messages and the other nodes that do not belong to
  a folder are copied there, and reported through `PstCopyOptions.Progress`. `PstCopyOptions.CancellationToken`
  stops the copy there and while the folders are written; the file is then removed.
* **A damaged source does not make the copy grow without end.** Subnode lists that name one list more than once
  below a node, or that nest deeper than 256 lists (a message attached 64 deep is 130), are damage; and a copy writes
  at most four times the size of the file and 64 MB more of the data it copies, however often the nodes name the same
  blocks. The real files copy less than the size of the file.
* **A damaged message can be skipped.** With `PstCopyOptions.DamagedMessage` set, a message whose data or
  attachments cannot be read is reported to it and left out as if it had been named; what was written of it is
  undone with `NdbWriter.RollbackTo`. Without it, the damage stops the copy.
* **What cannot be copied is refused before anything is written**: ANSI files, whose blocks can be larger than
  those of a Unicode file, files with 4 KB pages, OST files, and a source that cannot be read to the end. The folders
  Outlook needs (root, top of the folders, search root, the folders with a role and those above them) cannot be
  left out.

The tests copy the Enron mailboxes and the Outlook files of java-libpst unchanged and compare the copy with the
original node by node, byte for byte; leave out and add messages and folders and check with `StoreConsistency`
that counts, tables, roles, search lists and named properties agree as scanpst checks them; and read every copy
with XstReader.

## Reporting on a file

`Inspection.PstReport` reads a file from the header down to the messages and says what it found; `PstInspector`
does the reading, in stages with a class each. They use the reader's layers with their checks turned off and make the
checks themselves, so that a part that fails one is noted and the parts after it are still looked at:

* `HeaderStage`, the header: both checksums, the end of the file against its length, the counters against the IDs in
  use;
* `TreeStage`, the two B-trees, walked page by page: type, ID, signature and checksum of every page, the levels, the
  order of the keys;
* `BlockStage`, every block: place, size, ID, signature and checksum, and for the blocks that list blocks every
  reference; the references are counted and compared with the count each block keeps;
* `SpaceStage`, the allocation maps of a Unicode PST against a map of the space the pages and blocks take, and the
  free space for data it still holds;
* `ContentStage` with `FolderStage` and `MessageStage`, the store, every folder with its three tables, and every
  message: what each says of the others.

The names in the text of a report come from the file: control characters and the marks that turn the direction of
text are written as `\uXXXX`, so a name cannot add lines to the report or steer a terminal, and a folder path is
shortened to 1024 characters, its names to 256.

It keeps about 32 bytes for each block and each node of the file and one bit for every 64 bytes, so a file of
50 GB takes a few hundred megabytes; with `CheckBlocks` it reads the whole file once. The findings carry a code
that stays the same, and `PstFinding.Meaning` says what a finding of that kind comes from. The severities are set
by what real files show: the Enron mailboxes and the Outlook files of java-libpst give no errors and no warnings,
and the tests change files the ways the report is to find (a byte in a block, bytes after the end, a counter set
back, a message moved in the node B-tree with the checksum put right) and damage them at random.

## Changing a file in place

`PstExportSession.Update` (and `StoreWriter.Update` below it) changes a Unicode PST where it lies. It does what a copy
does, with the same plan and the same code in `ChangedStoreWriter`: the folders that change get new tables, everything
else stays. What differs is in `StoreCopier` and `StoreUpdater`, and below them: the store writes to an `NdbUpdater` instead of an `NdbWriter`, and a node that does not
change is kept (`NodeKeeper`) instead of copied (`NodeCopier`). Both implement `INodeCarrier`; `NdbOutput` is what
`NdbWriter` and `NdbUpdater` have in common. Nodes of the file that the store neither keeps nor writes are deleted,
so leaving out works as in a copy. Of a node that stays as it is, which in a large file is nearly every node, the
updater notes one bit; what it notes to undo a step is kept back to the last mark only (`NdbOutput.CreateMark`).

`PstChangeOptions` holds what can change, for a copy (`PstCopyOptions`) and in place (`PstUpdateOptions`) alike:
messages and folders left out, messages and folders moved, folders renamed, messages marked as read or unread, and
properties set or removed, named ones included. Moves come before deletions, so what moves out of a folder that is
deleted stays. A message whose properties change gets a new property context; its recipients, attachments and the
values in subnodes that stay are kept. A moved message takes its row of the old contents table to the new one, a
moved folder its row of the old hierarchy table.

* **Nothing the file uses is written over.** `SpaceMap` reads the allocation maps (one bit per 64 bytes, one map per
  region of 248 KB, MS-PST 2.2.2.7.2) and hands out only space that was free when the change began, first fit, with
  regions added at the end when none is left. Blocks given up are freed only after the new header is in the file.
  Until then the file still is what it was, so a reader that has it open keeps reading it. Once that header is on
  the disk the change is made: a failure while the freed space is marked leaves the maps marked as not valid and is
  not reported as a failure of the change.
* **Data is checked before it is changed.** A data tree the change reads block by block is checked as the reader checks
  it: a block or a list named twice is damage, since keeping one place and giving the other new content would give
  the block up while the new list names it. Space is given up only within the end the file had when the change
  began.
* **Allocation maps are not taken at their word.** A map is checked by its CRC only, which a program that writes
  wrong maps gives them all the same. So the maps a header calls valid are held against what the B-trees use, made
  as for a rebuild, before anything is written; space a map calls free that a page or block takes counts as used.
  When a map was wrong, the change ends with `fAMapValid` cleared, so that every map is made anew.
* **Allocation maps that are not valid are rebuilt.** Outlook clears `fAMapValid` in the header while it has a file
  open; the Enron files all have it cleared. Their maps are rebuilt from the B-trees: every page of the node and
  block B-trees, every block the block B-tree lists, and the map pages. The PMaps (deprecated) are left as they are;
  the FMaps get, for each region from region 128 on, the longest run of free units, capped at 255, which is what
  MS-PST says and what the 357 MB Enron mailbox has.
* **B-trees are written copy-on-write.** `BTreeUpdater` writes only the pages on the path to an entry that changes,
  splits full pages evenly, drops empty ones and lets a root with one child go. The old pages are given up with the
  blocks.
* **Reference counts follow MS-PST 2.6.1.1.7.** A block referred to once counts 2. A node, a subnode list entry, an
  XBLOCK or XXBLOCK entry and an SIBLOCK entry are references; a block whose count drops below 2 is given up, and the
  blocks it lists lose a reference. The Enron files keep to this without exception. The counts are taken from the
  file; a damaged file, or another program, can count fewer references than a block has, and a block given up that
  way leaves a node that still names it without its data. With `PstUpdateOptions.VerifyReferenceCounts` the
  references to every block are counted before the change (`NdbUpdater.CountReferences`, one pass over the NBT and
  one over the internal blocks), and a count that is too low is taken as counted and written with the change, also
  for blocks the change does not touch. A count that is too high is left: it keeps a block that nothing names, which
  costs space and loses nothing.
* **A contents table is changed where it is.** When messages are added to a folder, leave it, move into it or
  change what their rows show, the contents table of the folder is not written anew (`TableChange`); nor is the
  table of a search folder that lists them. A new row goes after the last one: the last block of the row matrix is
  written anew and blocks follow it, the values go into the heap, and the row ID into the row index. A row that
  leaves gives its place to the last row of the table, which the row index then names there; the two blocks of the
  two rows are written, the values of the row give up their places in the heap, and a value in a subnode of its own
  goes with the subnode. A cell that changes is written in its block of the rows; a value in the heap stays where
  it is when it fits there, so the row is not written at all. Of the heap only the pages this touches are written
  (`HeapChange`), and above them the lists of blocks that change (`DataTreeChange`, `SubnodeListChange`); every
  other block of the table is referred to once more and stays. In a folder of 100,000 messages, a message marked
  as read writes about 9 KB, one that leaves about 80 KB and one added about 55 KB, where the table written as a
  whole takes 37 MB and the file grows by as much.
  * *The last row fills the gap.* [MS-PST] 2.6.2.4.7 has the rows after a deleted one move up, which would write
    all of the table after it. Outlook does not do that: in the Enron mailboxes every table has exactly the rows
    its index names, one after the other, and in a folder of one of them, at the two places where a row is missing
    from the run of IDs, lie the two rows with the highest IDs and the latest versions of the table. So the order
    of the rows of a table is not the order in which they came, here as in Outlook, and a folder lists its
    messages in the order of the rows.
  * *The row index* takes a record where its row ID belongs, and loses one anywhere. An item grows where it is
    while its page has room; one without room moves to another page and leaves its place to later values. A full
    item is halved and the level above names both halves; at the end of the index, where rows with rising IDs go,
    a new item beside the full one takes the record instead, and room for it to get full is kept in its page, so
    values do not fill the page and force it out. An item that loses its last record is given up, and the first
    key of an item is the key the level above has for it (MS-PST 2.6.2.2.4).
  * *A page of the heap* is written as Outlook writes it: the page map after the last item, the rest of the block
    free, a full block unless it is the last page, and its fill level noted. The Enron mailboxes have this layout
    in each of their 376 pages that are not the last one of a table. An item that is given up keeps its place in
    the map without bytes, and the next item added to the page takes it. Values go to the last page or to a page
    the change writes anyway; room in a page that no change touches again is not looked for.
  * *Values in subnodes.* Outlook keeps values of about a kilobyte and more (the names of many recipients) in
    subnodes of the table, in some folders for every fifth row. Such a subnode goes with its row, once the
    rows have been gone through to see that no other row names it. A value of more than 3580 bytes, which needs a
    subnode, is not given to a row this way.
  * *The table is written as a whole*, as in a copy, when it keeps its rows in its heap (a table of few rows),
    when it lacks a column that a row coming in fills, when a value needs a subnode of its own, when no row would
    be left, and when the pages read to be changed and the bytes added come to more than 16 MB, which are held
    until they are written. The tables of the Enron mailboxes lack columns this library fills for a new message,
    so the first message added to one of their folders writes the table once, with the columns; rows leave and
    change without that. The version of a row (`PidTagLtpRowVer`) is left as it is when a cell changes.
* **The header is written last.** `NdbUpdater.Commit` writes, waiting for the disk after each step: the header with
  the maps marked as not valid; the maps with the space taken, the map pages of new regions, the density list
  cleared (Outlook rebuilds it) and the new length; the header with the new B-trees, still marked as not valid; the
  maps with the space given up; the header marked valid. A change that stops at any point leaves the old or the new
  file, at most with maps marked as not valid, which the next change rebuilds. A change given up before the new
  header writes the old header back and cuts the file to its old length.
* **What it cannot do.** ANSI files and OST files are refused, as for a copy. Messages that do not change are not
  read, so a damaged one is not noticed (a copy reports it). The file never gets shorter: space given up is reused
  by later changes, and a copy compacts the file. The file is opened for writing for the whole session, so Outlook
  cannot have it open at the same time.
* **One writer at a time is the caller's business on Linux and macOS.** The file is opened so that others may read
  it and nobody else may write it. Windows enforces that. On Linux and macOS .NET only takes an advisory lock, and
  for this way of opening a shared one, so a second session on the same file opens it as well, and two changes at
  once write to the same free space and ruin the file. The library takes no lock of its own: a lock file next to
  the PST would stay behind after a crash, and locking the file itself against everyone would also keep readers
  out and keep a change from starting while a reader has the file open.

The tests make every change once in place and once as a copy with the same options, and compare the two files node
by node; check with `NdbConsistency` that no blocks or pages overlap, that the allocation maps, the free maps and the
free space in the header agree with the B-trees, and that every block counts its references; run on the Enron
mailboxes up to 357 MB and on the Outlook file of java-libpst with a valid density list; read the results with
XstReader; and stop a change at every write, flush and length change, once with the unflushed writes lost and once
with them on the disk, checking that the file is as it was or as it would be and that the next change leaves it whole.
Rows are added to tables, taken out of them and changed at every edge (a block of rows that is full or goes, an
item of the index that is full or loses its last record, an index that gets a level more, a list of blocks that
becomes a list of lists or one block, a value that moves to another page or leaves a subnode), in thousands of
random changes held against a model, and in the contents tables of the Enron mailboxes; `TableConsistency` then
checks every page of the heap and every record of the row index. A table changed where it is is compared with the
table of the copy row by row, as the two do not keep their rows in the same order.

## Threading

A `PstFile` may be read from any number of threads at once. Files are read with positional reads that share no
file position; a stream, which has one position only, is read under a lock. The page cache is locked, and what is
read on first use (subnode trees, the blocks of a table's rows, the name-to-ID map) is published so that every
thread sees it complete.

Writing a file is single-threaded inside the library. `PstExportSession` is the one place where other threads come
in: its `Add*` methods may be called from any thread, block (or await) while the queue is full, and hand the items
to the writer thread. That thread waits for items without the thread pool, so callers that block pool threads
cannot starve it.

## Trimming and Native AOT

The libraries set `IsAotCompatible`, which turns on the trimming, AOT and single-file analyzers; CI treats every
warning as an error. `tests/OutlookPst.AotSmoke` is published with Native AOT in CI, with every trimming and AOT
warning of every assembly as an error, and has to run without error on Linux, Windows and macOS.

The libraries also build with the recommended code analysis rules (`AnalysisMode` `Recommended`), so a new finding
fails CI as well. `src/Directory.Build.props` lists the few rules that are off and why: they are about style or about
names of the public API that follow MS-PST and MAPI. A finding kept on purpose is suppressed where it is, with its
reason.

[MS-PST]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/
[MS-OXOSFLD]: https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxosfld/
[MS-OXRTFEX]: https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxrtfex/
