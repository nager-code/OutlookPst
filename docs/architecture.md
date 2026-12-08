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

## Today: the writer

The writer streams a new file from front to back:

* `Ndb.NdbWriter` appends blocks as they are added and keeps only one small index entry per block and per node. At
  the end it writes the node and block B-trees, fills in the allocation maps and writes the header.
* `Ltp.PropertyContextBuilder`, `TableContextBuilder`, `HeapOnNodeBuilder` and `BthBuilder` turn properties and
  rows into heap blocks; values too large for the heap go into subnodes.
* `Messaging.StoreWriter` builds the store: message store, root and search folders, the folder tree, the contents,
  hierarchy and associated tables, named properties, and every message with its recipients and attachments.
* `Messaging.PstExportSession` puts a bounded queue in front of the store writer: any number of threads add items,
  and one writer thread of its own writes them in order. It splits the output into further files at a chosen size
  or before the limit Outlook accepts, and can seal a part as a complete file at a checkpoint.

The item models (`MessageItem`, `ContactItem`, `AppointmentItem`, `TaskItem`, `NoteItem`, `DistributionListItem`)
cover what Outlook needs to show and edit an item; `MessageItem.Properties` and `NamedProperties` take any further
property as it is.

## Next: the reader

The reader is written anew on the same foundation types, so reading and writing share one definition of every
structure. It is to:

* open ANSI (`wVer` 14/15), Unicode (`wVer` 23) and Unicode 4K (`wVer` 36, OST) files, unencrypted or with
  compressible or high encoding, and 4K blocks compressed with zlib;
* look nodes and blocks up in the B-trees without loading the whole tree, and read data and subnode trees lazily,
  as streams where values are large;
* resolve named properties through the name-to-ID map of the file;
* treat the file as untrusted: check every size, offset, count and depth against the file and the format's limits
  before use, follow every chain a bounded number of levels, detect cycles, and cap the size of a single value;
* avoid reflection, `dynamic` and `Marshal` (structures are read with `BinaryPrimitives`), so trimming and Native
  AOT keep working.

## Later: copying and changing files

Changing a PST builds on reading and writing:

1. **Lossless copy.** Unchanged nodes are taken over with their node ID and their block content; only the folder
   tables are written anew. Every property survives, also those OutlookPst does not know, entry IDs stay valid, and
   the copy is compacted on the way. Removing duplicates, merging and appending new mails become a copy with
   changes, which replaces the original file once it is complete and checked.
2. **Changing in place.** New and changed nodes are written to space that was free before the change started, the
   node and block B-trees are written anew, and the header is written last. Until the header is written the file
   still describes its old state, so a crash loses the change but not the file. This makes small changes (a read
   flag, one deleted mail) cheap on large files.

See the [roadmap](roadmap.md) for the order and the state of these steps.

## Threading

Reading and writing a single file is single-threaded inside the library. `PstExportSession` is the one place where
other threads come in: its `Add*` methods may be called from any thread, block (or await) while the queue is full,
and hand the items to the writer thread. That thread waits for items without the thread pool, so callers that block
pool threads cannot starve it.

## Trimming and Native AOT

The libraries set `IsAotCompatible`, which turns on the trimming, AOT and single-file analyzers; CI treats every
warning as an error. `tests/OutlookPst.AotSmoke` is published with Native AOT in CI, with every trimming and AOT
warning of every assembly as an error, and has to run without error on Linux and Windows.

[MS-PST]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/
