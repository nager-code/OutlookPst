# Reproduktionen zum Review 2026-12

Tests und Messungen, mit denen die Befunde aus [`../review-2026-12.md`](../review-2026-12.md) geprüft wurden. Sie
**belegen die Fehler**: Ein Test ist grün, wenn das bemängelte Verhalten auftritt. Als Regressionstests sind sie
deshalb so nicht geeignet. Beim Beheben eines Befunds wird der passende Test umgedreht und nach
`tests/OutlookPst.Tests` übernommen.

Damit sie nicht mitgebaut werden, enden die Dateien auf `.cs.txt`. So bringt man einen Test zum Laufen:

1. Die Datei als `.cs` nach `tests/OutlookPst.Tests/` kopieren.
2. Den Test ausführen:

   ```bash
   dotnet run --project tests/OutlookPst.Tests -c Release -- -class "OutlookPst.Tests.<Klasse>"
   ```

Die echten Testdateien braucht es wie bei der normalen Suite (`OUTLOOKPST_TESTDATA`).

| Datei | Klasse | Befunde |
|---|---|---|
| `WriterRepro.cs.txt` | `VerifyWriterTests` | 1.1, 1.2 (Bytes beim Abschließen), 1.5, 1.6, 1.8, 2.5, Session- und `Pst.Write`-Punkte |
| `NdbLtpRepro.cs.txt` | `VerifyFindingsTests` | 1.3, 1.4, 2.7, `BuildRowMatrix`, `PstOutputStream.Dispose` |
| `ReaderRepro.cs.txt` | `VerifyReaderTests` | 2.1, 2.2, 2.4, 2.6, `ContentLength`, `TryGetValue`, öffentliche Typen, Kultur im Report |
| `PerfMeasurements.cs.txt` | `VerifyPerfTests`, `VerifyWritePerfTests`, `VerifyRealTimesTests` | Abschnitt 5 (Messungen auf `zl_lay-k_000.pst`) |
| `ConverterRepro.cs.txt` | `ReviewReproTests` | 1.7, `ToAppointmentItem`, `ContentLine`, RRULE, ganztägige Termine, VALARM, Date-Header |
| `TnefRepro.cs.txt` | `ReviewTnefTests` | TNEF: Inline-Bilder und angehängte Mails |
| `ReadmeSnippets.cs.txt` | – | Alle C#-Beispiele aus dem README in einem Konsolenprojekt mit Verweis auf die drei Bibliotheken; nur `AddEmlFile` kompiliert nicht (CS1929) |
| `SpoolKill.cs.txt` | – | Konsolenprogramm zu 2.5: Spool-Datei nach `kill -9`, Exception oder `Environment.Exit` ohne `Dispose` |

**Behoben und ersetzt:** Die Reproduktionen zu 1.2 (`ScaledLimitRepro.cs.txt`, der Messteil in `WriterRepro.cs.txt`)
sind durch `tests/OutlookPst.Tests/PartSizeTests.cs` ersetzt. Die neuen Tests kommen ohne geänderte Konstante aus:
Sie setzen das Regionslimit über den internen Test-Seam der Session. `ScaledLimitRepro.cs.txt` ist entfernt.
`F14` in `NdbLtpRepro.cs.txt` ist umgedreht als
`UpdateTests.A_block_entry_that_names_the_place_of_another_block_does_not_give_that_space_up` übernommen.
`F13` ist umgedreht als
`UpdateTests.A_map_that_cannot_be_read_where_space_is_only_given_up_does_not_fail_a_change_that_is_made` übernommen.
`R11` in `WriterRepro.cs.txt` ist umgedreht als `RecurrenceBuilderTests` übernommen.
`R17` in `ConverterRepro.cs.txt` (1.7) ist umgedreht als die beiden Content-ID-Tests in `EmlMapperTests` übernommen,
`TnefRepro.cs.txt` (1.9) als die beiden `winmail.dat`-Tests dort.
`F21` in `ReaderRepro.cs.txt` (2.1) ist umgedreht als `DamagedValueTests` übernommen.
`F24` in `ReaderRepro.cs.txt` (2.4) ist umgedreht als `RtfTests.A_font_for_every_number_does_not_fill_the_memory_of_code_pages` übernommen.
`ReadmeSnippets.cs.txt` ist als `tests/OutlookPst.Tests/ReadmeSamples.cs` übernommen; `ReadmeTests` hält die Kopie mit der README gleich.
`S7` in `NdbLtpRepro.cs.txt` (`PstOutputStream.Dispose`) ist umgedreht als die beiden Flush-Tests in `ExportSessionTests` übernommen.
`S6` in `ReaderRepro.cs.txt` (Kultur im Report) ist umgedreht als `ReportTests.The_messages_of_the_report_are_the_same_in_every_culture` übernommen.
`R15` in `WriterRepro.cs.txt` (1.5) ist umgedreht als die beiden Resume-Tests in `ExportSessionTests` übernommen; der Teil zur reinen Magic-Prüfung ist nicht behoben (Kleinigkeit, und ohne Manifest nur noch Rückfall).
`S3_pst_write_…` in `WriterRepro.cs.txt` ist umgedreht als `PstWriteTests` übernommen.
`R18` in `WriterRepro.cs.txt` (Ordner nach Namen) bleibt gültig, denn Pfade aus Namen verhalten sich wie dokumentiert. Die neuen Wege über Rolle und `Nid` und `CreateMissingFolders` prüft `FolderAddressTests`.
`F22` in `ReaderRepro.cs.txt` (2.2) ist umgedreht als `DamagedFileTests.A_message_attached_to_itself_is_read_to_a_depth_and_no_further_and_reported` übernommen.
`S3_public_type_count` in `ReaderRepro.cs.txt` ist umgedreht als `PublicApiTests` übernommen; die ganze Liste prüft jetzt der Build gegen `src/*/PublicAPI.*.txt`. `S3_BuildRowMatrix_…` in `NdbLtpRepro.cs.txt` läuft weiter, weil die Tests die internen Typen sehen; von außen ist `DataTreeBuilder` nicht mehr erreichbar.
`S4_ContentLine` in `ConverterRepro.cs.txt` ist umgedreht als die beiden Tests zu Backslash und Parametern in `PimMapperTests` übernommen.
`S4_RRule` und `S4_RRule_culture` in `ConverterRepro.cs.txt` sind umgedreht als die drei RRULE-Tests in `PimMapperTests` übernommen. Der Kulturtest baut die Kultur nach: U+2212 allein reicht nicht, weil .NET dann auch den Bindestrich annimmt; es scheitern die Kulturen mit einem Richtungszeichen vor dem Minus.
`S4_AllDay_and_alarm_and_date` in `ConverterRepro.cs.txt`: der Teil zu ganztägigen Terminen ist umgedreht als die beiden Zonentests in `PimMapperTests` übernommen.
Der VALARM-Teil von `S4_AllDay_and_alarm_and_date` ist umgedreht als die beiden Erinnerungstests in `PimMapperTests` übernommen.
Der Date-Teil von `S4_AllDay_and_alarm_and_date` ist umgedreht als `EmlMapperTests.A_mail_without_a_date_takes_its_times_from_its_hops_and_then_from_its_file` übernommen.
