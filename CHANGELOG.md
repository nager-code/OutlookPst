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

### Fixed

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
- `Nid.NormalFolderTemplate` and `Nid.SearchFolderTemplate` have the values of the format, 0xA1 and 0xC1, instead of
  0xA21 and 0xE21.

The findings of the security review in `docs/security-review-2026-12.md`:

- A calendar whose components nest more than 16 levels deep is read without them, instead of ending the process
  with a stack overflow; this was reachable through a mail with an invitation too.
- The name-to-ID map decodes each named-property name once per string-stream offset and shares it, so a file whose
  map points many entries at one name no longer needs memory in proportion to the number of entries.
- Reading a folder's subfolders grows its list as the rows are read, instead of reserving room for every row the
  table claims up front; a damaged table claiming billions of rows in blocks the file lacks no longer asks for
  gigabytes before the first row is read.
- A change in place checks every place its allocation map offers against the blocks and pages the B-trees hold, and
  refuses one a live block or page still uses; a file whose map is marked valid but points at live space as free can
  no longer make a change write over data the file still uses.
- A one-off address drops any NUL from its display name, address type and address, so a NUL in a name can no longer
  shift the reply-to and address-book address away from the address that is shown.
- A recurring series caps a changed occurrence's subject and location at 255 characters and keeps at most 65,535
  changed occurrences, so none of the 16-bit lengths in the PidLidAppointmentRecur value can overflow and have a
  reader take the rest of the value as a structure of its own.
- The text report escapes every control character, line separator and bidirectional override that comes from the
  file (as `\uXXXX`) and quotes names and paths, so a store name, folder name or message class can no longer forge
  a line of the report or steer the terminal of someone reading it; the JSON form already escaped them.
- The report reads a message class and the store name bounded to 256 characters and keeps at most 1,000 distinct
  message classes apart, with the rest under `(other)`, so a file can no longer blow up the report's memory with a
  flood of distinct classes or a single huge one.
- Reading a folder's subfolders stops with a format error past 256 levels of nesting, so a folder whose hierarchy
  table lists itself or a folder above it no longer lets a walk descend without end (or overflow a recursive
  caller's stack).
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
  `NullReferenceException`, and the public `EmlMapper` conversion methods now document the `ArgumentNullException`
  and `FormatException` they can throw.
- A message's cached attachments and recipients, a folder's subfolders, a table's columns and the named-property
  map's entries are handed out read-only, so one caller can no longer cast the result back to the backing list or
  dictionary and clear it or rewrite names for every later reader of the same file.
- `PstReport.Create` opens the file denying other writers (`FileShare.Read`), and `PstFile.Open` has an overload
  that chooses the share mode; both `Open` overloads document that a concurrent writer's changes become visible
  only block by block.
- A `winmail.dat` nested inside `winmail.dat` is opened one level at a time, and the decoded bytes of each level
  are counted against a 128 MiB per-message budget, so deep nesting leaves the deeper levels packed instead of
  re-decoding the same content at every level without bound.
