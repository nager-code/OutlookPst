# Changelog

What changes from one release of the packages to the next. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the versions follow
[Semantic Versioning](https://semver.org/spec/v2.0.0.html). A tag `v1.2.0` publishes the packages as version 1.2.0,
and only if this file has a section `## [1.2.0]`.

## [Unreleased]

The first release. OutlookPst started from the writer of [PST Builder](https://github.com/duplicati/PST-Builder) 1.4.1.

### Added

- Writing Unicode PST files: mails, contacts, appointments with recurrences, tasks, notes and distribution lists, in
  folders by name, by role or by node ID. Large exports split into numbered parts below a size limit, can be resumed
  and report their progress.
- Reading PST and OST files (ANSI, Unicode and 4K, with any block encoding): stores, folders, messages, recipients,
  attachments, bodies, named properties.
- Copying a Unicode PST without loss, leaving messages and folders out and adding new ones, and changing one in
  place, where a crash leaves either the old or the new state of the file.
- `PstReport`: a report on a PST or OST file from its header down to its messages, which notes damage and goes on.
- `OutlookPst.Eml`: MIME mails (`.eml`) as PST messages, with attachments streamed from the file, attached mails as
  embedded messages, and `winmail.dat` unpacked.
- `OutlookPst.Pim`: vCard 2.1 to 4.0 contacts and iCalendar events and to-dos as PST items.
- The public API is checked in the build (`PublicAPI.Shipped.txt`, `PublicAPI.Unshipped.txt`), and the libraries
  build with the recommended code analysis rules.
- Trimming and Native AOT: the libraries are analyzed for both, and CI runs a Native AOT program that uses them.
- `PstUpdateOptions.VerifyReferenceCounts`: a change in place counts the references to every block first, so a
  block the file counts too few references for is not given up while a node still names it.
- `MessageItem.Tag`: a mark of the caller's own for a message, such as its ID in the caller's store. It is not
  written to the file; when the message cannot be written, it comes back in `ExportItemError.Tag`, so that the caller
  knows exactly which of its messages are not in the PST.
- `PstItem.Tag`, `CreationTimeUtc` and `LastModificationTimeUtc`: contacts, appointments, tasks, notes and
  distribution lists take a mark of the caller's own as mails do, and the dates Outlook shows as "Created" and
  "Modified"; without them an item has the time at which it is added, as before.
- `ContainerClasses`: the names of what a folder holds (`IPF.Contact`, `IPF.Appointment`, …), for the
  `containerClass` of `AddMessage` and `EnsureFolder` and for item types of the caller's own.
- `PstExportSession.SetSpecialFolderAsync` can be called without a cancellation token, as the other methods.
- `PstAttachment.SafeFileName`: a name to save an attachment under in a folder of one's choice, without a path,
  hidden characters, characters Windows does not take or a device name.
- The report notes what Outlook acts on by itself and attackers have used (`docs/security-review-2026-12-known-patterns.md`):
  a reminder whose sound is on another machine (`reminder-sound-remote`, CVE-2023-23397), an attachment that refers
  to a file (`attachment-by-reference`), an attachment name with a path or hidden characters (`attachment-name`), a
  folder with a home page (`folder-home-page`, CVE-2017-11774), custom forms (`folder-forms`) and rules
  (`folder-rules`), and a damaged attachment (`attachment-unreadable`).

### Changed

The API of 0.2 changed where it took numbers and long parameter lists; what was written before is written the same.

- `PstExportSession.Add` and `AddAsync` take every item that is not a mail (`IPstItem`: contacts, appointments, tasks,
  notes, distribution lists and types of the caller's own). They replace `AddContact`, `AddAppointment`, `AddTask`,
  `AddNote`, `AddDistributionList` and their `Async` counterparts; `FolderItem.Add` replaces the same methods of
  `FolderItemExtensions`.
- Enumerations instead of numbers: `MessageItem.Flags` (`PstMessageFlags`), `Importance` (`PstImportance`) and
  `Sensitivity` (`PstSensitivity`) of messages, appointments and tasks, `RecipientItem.RecipientType`
  (`PstRecipientType`) and `TrackStatus` (`PstMeetingResponse`), `AppointmentItem.BusyStatus` (`PstBusyStatus`),
  `TaskItem.Status` (`PstTaskStatus`), `NoteItem.Color` (`PstNoteColor`), and the `flags` of the `EmlMapper` and
  `EmlExtensions` methods. The values are the same, so a number of one's own can be cast. The constants
  `PropertyTags.MsgFlag*`, `RecipType*`, `Importance*` and `Sensitivity*` with the same values are gone.
- The enumerations for the values of messages and items all begin with `Pst`, as `PstImportance` did before:
  `AttendeeType`, `MeetingResponse` and `FollowUpFlag` are now `PstAttendeeType`, `PstMeetingResponse` and
  `PstFollowUpFlag`. Their members and values are the same.
- `PstExportOptions` holds what `Create`, `CreateSplit`, `CreateResumable` and `Resume` took as parameters: the name of
  the store, the size of the queue, the progress and the compression, as in
  `Pst.Create("out.pst", new PstExportOptions { StoreDisplayName = "Archive", Compress = true })`. For `CreateCopy` and
  `Update`, the queue and the progress of the items added are in `PstCopyOptions` and `PstUpdateOptions`
  (`QueueCapacity`, `ItemProgress`, `ItemProgressInterval`).
- The settings of `PstCopyOptions` and `PstUpdateOptions` are given when the options are made, as those of all
  other options (`new PstUpdateOptions { VerifyReferenceCounts = true }`); they can no longer be assigned afterwards.
  What is to change (`LeaveOut`, `Move`, `MarkAsRead`, `SetProperty`, `RenameFolder`) is added as before.
- `ContactItem`, `AppointmentItem`, `TaskItem`, `NoteItem` and `DistributionListItem` derive from `PstItem`, which has
  their `ToMessageItem`.

### Fixed

- A folder of a store written in one call (`Pst.Write`) takes the class of the items added to it, as in an export:
  a folder of contacts had no class, so Outlook took it for a folder of mails.
- Items for the deleted items folder (`FolderPath.FromSpecialFolder(SpecialFolder.DeletedItems)`) of a file that is
  copied or changed and names no such folder: they were refused, and now go to a "Deleted Items" that is made for them,
  as for every other role.
- An export that is resumed and stops again before it has written anything keeps the roles of its folders for the next
  time it is resumed.

The findings of the review in `docs/review-2026-12.md`, among them:

- An export part stays below its size limit, including what completing it writes.
- A change in place gives up the space of a block only where the block's trailer confirms it.
- A change in place is no longer reported as failed once its new header is written.
- Resuming an export takes only the parts of its own export.
- A recurring series may have more than 5000 occurrences.
- Inline pictures of mails are those the HTML body shows; pictures and mails in `winmail.dat` are kept.
- iCalendar dates, floating times and alarms are read in the zone of the calendar and from every alarm; a
  recurrence rule a PST cannot hold is left out instead of becoming another one.
- A new file marks as used only the space its blocks and pages use.
- `PstAttachment.ContentLength` is 0 for an attached message, as documented, instead of throwing.
- The pages of every heap a new file holds are laid out as Outlook lays them out, with the fill levels the format
  asks for, and a message with more than 2047 small values can be written.
- A copy of a file keeps messages attached to messages as deep as the writer nests them (64 levels); it stopped
  at 31 and called the file damaged.
- The report compares each folder with the folders it lists once, not by going through all folders for each of
  them: for 40,000 folders 1.3 s instead of 20 s.
- A change in place of a table whose index has an item larger than a heap item may be writes the table as a whole
  instead of failing with an `ArgumentException`.
- A change in place refuses a file with a block on the pages of its allocation maps before it writes anything, and
  keeps only what an FMap page says when the page is one.
- Compressed RTF that claims 2 GiB or more is too large to read (`PstValueTooLargeException`) under any limit,
  instead of an `OverflowException`.
- `Nid.NormalFolderTemplate` and `Nid.SearchFolderTemplate` have the values of the format, 0xA1 and 0xC1, instead of
  0xA21 and 0xE21.
- An iCalendar rule that picks its days in a way a PST has no pattern for (`BYMONTHDAY=1,15`, `BYDAY=5MO`,
  `BYDAY=-2FR`, `BYYEARDAY`, `INTERVAL=1000`) is left out instead of becoming another one, and one a PST says in another way
  (`FREQ=DAILY;BYDAY=MO,TU,WE,TH,FR`, `BYMONTHDAY=-1`, `BYMONTH=3,9`) keeps its days. `UNTIL` ends a series at its
  time, not with its day, and the weeks of a rule without `WKST` start on Monday.
- A cancelled occurrence of a series is deleted from it instead of staying in the calendar, and of several changes to
  one occurrence the latest is taken.
- The time zone of an appointment is right for zones that gave up switching between standard and daylight time
  (Vancouver, Edmonton, Winnipeg), which were an hour off with current time zone data.
- The dates of a task are written as days in the user's time zone (`TaskItem.TimeZone`, which the iCalendar import
  sets), and its recurrence starts on that day; they were a day early east of UTC. A task with a start date always has a
  due date.
- A birthday or anniversary is written at 11:59 UTC and as a local date, as the format asks for, so it is not a day
  early west of UTC.
- An iCalendar event does not end before it starts, and an all-day event has at least one day.

The findings of the security review in `docs/security-review-2026-12.md`:

- A calendar is read with only the components that are mapped (the calendar, its events, its first task and up to
  16 alarms of each) and the lines of them that are read; every other component is passed over, however deep it
  nests, instead of ending the process with a stack overflow. This was reachable through a mail with an invitation
  too.
- The name-to-ID map decodes each named-property name once per string-stream offset and shares it, and the names
  it reads may take no more than the stream holds, so a file whose map points many entries at one name, or into
  one long name at many places, no longer needs memory in proportion to the number of entries.
- Reading a folder's subfolders grows its list as the rows are read, instead of reserving room for every row the
  table claims up front; a damaged table claiming billions of rows in blocks the file lacks no longer asks for
  gigabytes before the first row is read.
- A change in place holds an allocation map that the header calls valid against the blocks and pages the B-trees
  hold, so space a live block or page uses is never taken, whatever the map says; when a map was wrong, the change
  leaves the maps marked as not valid, and the next change makes them anew.
- A one-off address drops any NUL from its display name, address type and address, so a NUL in a name can no longer
  shift the reply-to and address-book address away from the address that is shown.
- A recurring series caps a changed occurrence's subject and location at 65,534 characters and keeps at most 65,535
  changed occurrences, so none of the 16-bit lengths in the PidLidAppointmentRecur value can overflow and have a
  reader take the rest of the value as a structure of its own.
- The text report escapes every control character, line separator and bidirectional mark, embedding, override and
  isolate that comes from the file (as `\uXXXX`) and quotes names and paths, so a store name, folder name or message class can no longer forge
  a line of the report or steer the terminal of someone reading it; the JSON form already escaped them.
- The report reads a message class and the store name bounded to 256 characters and keeps at most 1,000 distinct
  message classes apart, with the rest under `(other)`, so a file can no longer blow up the report's memory with a
  flood of distinct classes or a single huge one.
- Reading a folder's subfolders leaves out a row that names the folder itself or a folder above it, and a row that
  comes twice, so a walk down the folders of a damaged file comes to an end however the file nests them; deep
  folder trees of sound files are read whole.
- A split or resumable export writes its manifest and its compressed parts through a fresh, unpredictably named
  temporary file (owner-only for the manifest on Unix) and refuses to follow a symbolic link planted at a part's
  name, so a local user who can write the output directory can no longer make the export overwrite a file
  elsewhere.
- The README shows a `nuget.config` with package source mapping that binds `OutlookPst*` to the GitHub Packages
  feed, so a package of the same name appearing on nuget.org cannot be pulled in its place.
- The release workflow builds the packages in a job that cannot write packages and publishes them from a separate
  tag-only job that builds nothing; its checkouts keep no credentials and its actions are pinned by commit.
- Converting a MIME mail keeps at most 10,000 recipient rows and 10,000 attachments on one message; the remaining
  recipients stay in the transport headers (nothing is lost) and extra parts are left out, so a single mail that
  names hundreds of thousands of addresses or parts no longer costs gigabytes to convert and write.
- `IcalMapper.IsTask` throws the documented `ArgumentNullException` for a null argument instead of a
  `NullReferenceException`; the public `EmlMapper` conversion methods document the `ArgumentNullException` and
  `FormatException` they can throw, and `Pst.Write` its `NotSupportedException` for an item with more subnodes or
  heap pages than one node of the format can address.
- A message's cached attachments and recipients, a folder's subfolders, a table's columns and the named-property
  map's entries are handed out read-only, so one caller can no longer cast the result back to the backing list or
  dictionary and clear it or rewrite names for every later reader of the same file.
- `PstReport.Create` opens the file denying other writers (`FileShare.Read`), and `PstFile.Open` has an overload
  that chooses the share mode; both `Open` overloads document that a concurrent writer's changes become visible
  only block by block.
- A `winmail.dat` nested inside `winmail.dat` is opened one level at a time, and the decoded bytes of each level
  are counted against a 128 MiB per-message budget, so deep nesting leaves the deeper levels packed instead of
  re-decoding the same content at every level without bound.

Found by the same review on a parallel branch and merged with the fixes above:

- Data that names a block or a list of blocks more than once is reported where it is named, before anything is
  looked up for it, and is not changed in place.
- The rows of a table count against `PstReadOptions.MaxValueLength` before they are read, so a file cannot claim
  gigabytes of rows in blocks it lacks.
- A copy does not copy subnode lists that a file names again and again, nor write more than four times the size
  of the file it copies and 64 MB; a copy is not written over its own source through a symbolic or hard link.
- Folders whose names hold the separator of folder paths are copied and kept apart.
- An application time past the year 9999 is reported as damage instead of throwing an `ArgumentException`.
- The numbers of a calendar are read whatever the culture of the thread.
- The header of a new file is written once what it names is flushed, and an output that cannot be flushed is
  closed all the same.
- A change in place gives up no space beyond the end the file had.

The findings of the comparison with known attacks in `docs/security-review-2026-12-known-patterns.md`:

- A new file keeps of the name of an attached file only the last part of a path, as RFC 2183 asks of a mail program,
  and no control characters, line separators or bidirectional marks, embeddings, overrides and isolates. A mail whose
  attachment is named `../../../.ssh/authorized_keys` or `Rechnung` U+202E `fdp.exe` no longer brings that name into
  the file, where a program that saves attachments under their names would write outside its folder or show an
  executable as a PDF. An attached message keeps the slashes of its subject.
