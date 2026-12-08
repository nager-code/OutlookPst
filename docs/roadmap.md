# Roadmap

OutlookPst is to replace the two PST libraries that MailViewer and MailExporter use today: a vendored copy of
PST Builder in each (writing new files only) and XstReader in MailViewer (reading only, with `dynamic` and
`Marshal` calls that break trimming and Native AOT). Neither can change an existing file.

| Step | Content | State |
|---|---|---|
| 0 | One library for both applications: the writer taken over from PST Builder and reworked, tests that read every written file back with an independent reader, CI with trimming and Native AOT checks, NuGet packages | done |
| 1 | Reader for the node database and the LTP layer: ANSI, Unicode and Unicode 4K files, encodings, lazy B-tree lookups, heaps, B-trees on heaps, property and table contexts, named properties; hardened against damaged and prepared files; tested with the Enron corpus | done |
| 2 | Reading API for folders, messages, recipients, attachments and attached messages, with bodies (plain, HTML, compressed RTF, HTML and text encapsulated in RTF); compared with XstReader on real files; MailViewer moves from XstReader to OutlookPst | done |
| 3 | Lossless copy: unchanged nodes taken over as they are, items left out or added, folder tables written anew; MailViewer removes duplicates without losing calendars, contacts, tasks and notes, MailExporter appends new mails to its PST instead of writing it anew | done |
| 4 | Changing files in place: free-space allocation from the allocation maps, node and block B-trees written copy-on-write, header written last, crash-safe at every write; read flags, properties, moves, renames, deletions, new items; MailExporter appends in place | done |
| 5 | Wider validation: more real files (ANSI, OST, encrypted, larger than 4 GB, with search folders), comparison with libpff, checks in Outlook and with `scanpst`, fuzzing | continuous |

## Principles for every step

* Each step leaves the library in a state that can be released.
* What is read or written is checked by a second implementation (XstReader, later libpff) and with real files, not
  only by the code that wrote it.
* The public API of a step is settled before the applications move to it; until 1.0 it may still change.
