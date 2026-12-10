# Sicherheitsprüfung OutlookPst – Dezember 2026

Stand: Commit `f770f2d` (Branch `claude/sweet-planck-nn5sb7`), nach den Fixes aus
[`review-2026-12.md`](review-2026-12.md).

Die Prüfung sieht das Projekt mit den Augen eines Angreifers, der noch Lücken finden will. Vier Bereiche wurden
getrennt untersucht:

* der Leser von PST- und OST-Dateien;
* das Ändern an Ort und Stelle und das Kopieren, jeweils mit einer präparierten Quelle, dazu alles, was die Bibliothek
  im Dateisystem anlegt;
* die Konverter für EML, TNEF, RTF, iCalendar und vCard;
* der Report und das Lesen aus mehreren Threads.

Dazu kommen die CI und die Pakete.

Ein ergänzender Differential-Test schickt fünf korrupte Dateien durch OutlookPst, XstReader und libpst; er steht in [`security-review-2026-12-differential.md`](security-review-2026-12-differential.md) und bestätigt S2, S3 und S11 gegen unabhängige Leser.

Jeder Befund unten ist **mit einem lauffähigen Proof of Concept auf `f770f2d` bestätigt**. Die Proben liegen in
[`security-review-2026-12-repro/`](security-review-2026-12-repro/). Was nur vermutet ist, steht getrennt am Ende.

## Bedrohungsmodell

* **Angreifer:** Er liefert eine Datei, die eine Anwendung mit der Bibliothek liest, umwandelt oder ändert. Das kann
  eine PST/OST, eine EML, eine `winmail.dat`, eine `.ics` oder eine `.vcf` sein. Typische Opfer sind ein
  Archivierungsdienst, ein Migrationswerkzeug oder ein forensischer Report.
* **Erwartung der Anwendung:**
  * Sie fängt die dokumentierten Exceptions ab (`PstFormatException`, `PstValueTooLargeException`).
  * Sie erwartet, dass eine kleine Datei auch wenig Speicher und Zeit kostet.
  * Sie erwartet, dass eine erfolgreiche Änderung die Datei nicht beschädigt.
* **Lokaler Angreifer:** Für zwei Punkte (S9, S15) ist er im selben Verzeichnis oder auf demselben Rechner.

## Übersicht

| # | Befund | Schwere | Auslöser |
|---|---|---|---|
| S1 | Verschachtelte iCal-Komponenten beenden den Prozess (StackOverflow) | **hoch** | `.ics` ab 80 KiB, auch als Teil einer EML |
| S2 | Named-Property-Map dekodiert einen Namen 32.768-mal | **hoch** | PST von 365 KB → OutOfMemory in 1 GiB |
| S3 | `GetFolders()` reserviert Platz nach der behaupteten Zeilenzahl | **hoch** | OST von 2,1 MB → 8,5 GB angefordert |
| S4 | Eine präparierte AMap lässt die Änderung an Ort und Stelle Live-Daten überschreiben, mit Erfolgsmeldung | **hoch** | PST mit gültigen CRCs, AMap-Bits auf „frei“ |
| S5 | NUL im Anzeigenamen fälscht die Adresse in One-off-EntryIDs | mittel | EML-Header oder iCal-`CN` |
| S6 | 16-Bit-Längen im Serienblob laufen über und fälschen dessen Rest | mittel | Ausnahme mit Betreff über 64 Ki Zeichen |
| S7 | Der Text-Report gibt Steuerzeichen und Zeilenumbrüche der Datei roh aus | mittel | Ordnername, Speichername, Nachrichtenklasse |
| S8 | Der Report hält Nachrichtenklassen ungekürzt; geteilte Blöcke vervielfachen sie | mittel | PST von 9,5 MB → 534 MB gehalten |
| S9 | Nebendateien mit festem Namen folgen einem vorab angelegten Symlink | mittel | lokaler Angreifer im Ausgabeverzeichnis |
| S10 | Empfänger und MIME-Teile einer EML vervielfachen den Speicher | mittel | EML von 14 MiB → 2,7 GiB Spitze |
| S11 | Ein Ordner kann sich selbst als Unterordner listen, ohne Tiefengrenze | mittel | PST mit umgebogener Hierarchietabelle |
| S12 | Dependency Confusion: Das README nennt den GitHub-Feed ohne Package Source Mapping | mittel | fremdes Paket gleichen Namens auf nuget.org |
| S13 | Undokumentierte Exceptions der Konverter und von `Pst.Write` | niedrig | leere EML, `IsTask(null)`, > 173.400 Teile |
| S14 | Gecachte Listen und Wörterbücher werden veränderbar herausgegeben | niedrig | Code im selben Prozess |
| S15 | Lesen und Report sehen keinen festen Stand der Datei | niedrig | Schreibzugriff auf die Datei während des Lesens |
| S16 | Jede Ebene verschachtelter `winmail.dat` kopiert den Inhalt neu | niedrig | durch die Tiefengrenze 32 auf etwa 6× begrenzt |
| S17 | Der Pack-Job baut mit einem Token, das Pakete schreiben darf | niedrig | kompromittierte Abhängigkeit oder Action |

## Stand der Behebung

| # | Stand | Tests |
|---|---|---|
| S1 | 🟢 behoben: `ReadComponents` legt nur noch die Komponenten an, die abgebildet werden (Kalender, Ereignisse, erste Aufgabe, je bis zu 16 Alarme), mit den Zeilen, die gelesen werden; jede andere Komponente wird samt Inhalt übersprungen und ihre `BEGIN`/`END` nur gezählt, wie tief sie auch verschachtelt ist (Zusammenführung mit main). Damit ist auch die Rekursion in `Configure` auf drei Ebenen begrenzt. | `PimMapperTests.Components_nested_too_deep_are_left_out_and_the_event_after_them_is_read`, `EmlMapperTests.An_invitation_with_components_nested_too_deep_inside_its_event_is_read` (beide auf einem Thread mit 256 KiB Stack; alter Code: Exit 134, „Stack overflow at IcalMapper+Component.Configure“), `PimMapperTests.Lines_of_a_calendar_that_are_not_read_are_not_kept_while_it_is_read` (main) |
| S2 | 🟢 behoben: `NamedPropertyMap.Read` liest jeden Namen nur einmal je Offset im String-Stream und teilt die Zeichenkette; die gelesenen Namen dürfen zusammen nicht mehr Bytes belegen, als der Stream hat, sodass sich überlappende Namen als Schaden gemeldet werden (Fassung aus main). | `NamedPropertyMapTests.Entries_that_name_the_same_offset_share_one_decoded_string`, `DamagedFileTests.A_name_to_ID_map_whose_entries_all_name_one_long_name_keeps_it_once`, `DamagedFileTests.A_name_to_ID_map_whose_names_overlap_is_reported_once` (main); Korpus `name-map-names-overlap.pst` (vorher 252 MiB ohne Schadensmeldung) |
| S3 | 🟢 behoben: `PstFolder.ReadFolders()` legt die Liste ohne Startkapazität an und lässt sie beim Lesen der Zeilen wachsen; die aus den behaupteten Blockgrößen abgeleitete `RowCount` dient nicht mehr als Reservierung. Es war die einzige Vorab-Reservierung aus einer dateibehaupteten Zahl – die übrigen `new List<>(x.Count)` zählen bereits eingelesene Sammlungen. | `DamagedFileTests.A_hierarchy_table_whose_rows_live_in_blocks_the_file_lacks_does_not_size_a_list_from_the_count` (misst die Allokation des eigenen Threads; alter Code: ~397 MB, bevor eine Zeile gelesen ist, dann `PstFormatException`) |
| S4 | 🟢 behoben: `SpaceMap` ermittelt beim Öffnen einer als gültig markierten Map aus den B-Bäumen, was belegt ist (`MapsOfTrees`), und hält jede Map beim Laden dagegen: was die B-Bäume nutzen, gilt als belegt, was die Map auch sagt. Hat eine Map lebenden Platz frei genannt (`FoundWrongMaps`), schreibt die Änderung die korrigierten Maps und hinterlässt im Header „Maps nicht gültig“, sodass Outlook oder die nächste Änderung alle neu aufbauen (Fassung aus main; die eigene Variante `GuardLive`, die solche Änderungen ablehnte, ist beim Merge entfallen). | `UpdateTests.Allocation_maps_that_call_used_space_free_do_not_make_a_change_write_over_the_file` (main: alle Nachrichten lesen sich wie vorher, `AMapValid` 0, die nächste Änderung macht die Maps neu) |
| S5 | 🟢 behoben: `EntryId.OneOff` entfernt eingebettete U+0000 aus Anzeigename, Adresstyp und Adresse, sodass die Terminatoren die echten Grenzen markieren und ein NUL im Namen die Adresse nicht mehr verschiebt. | `EmlMapperTests.A_NUL_in_a_one_off_display_name_does_not_shift_the_address`, `EmlMapperTests.A_NUL_in_an_address_display_name_does_not_rewrite_the_one_off_entry_ids_in_the_store` (alter Code: Absender, Reply-To und Empfänger trugen die hinter dem NUL geschmuggelte Adresse) |
| S6 | 🟢 behoben: `RecurrenceBuilder` kürzt Betreff und Ort einer Ausnahme auf 65.534 Zeichen (`Fitted`, ohne ein Surrogatpaar zu teilen) und begrenzt die Zahl der Ausnahmen auf 65.535 (`Take(MaxExceptions)`), sodass kein 16-Bit-Feld überläuft und Zähler und geschriebene Blöcke übereinstimmen (Grenzen aus main; die eigene Fassung kürzte auf 255 Zeichen). | `RecurrenceBuilderTests.An_exception_subject_longer_than_a_16_bit_length_is_capped_in_the_blob`, `RecurrenceBuilderTests.More_exceptions_than_a_16_bit_count_can_name_are_capped_to_what_is_written` (alter Code: die Länge lief auf 9 über und erfand eine zweite Ausnahme, bzw. `ExceptionCount` 0 bei 65.536 geschriebenen Blöcken), `MessagingTests.A_series_with_more_exceptions_or_longer_texts_than_its_blob_counts_stays_within_its_fields` (main) |
| S7 | 🟢 behoben: Der Text-Report schreibt jede Zeichenkette aus der Datei über `Printable` (aus main: Steuerzeichen, U+2028/2029, ALM, LRM/RLM und die Bidi-Einbettungen, -Überschreibungen und -Isolierungen als `\uXXXX`) und setzt Namen und Pfade mit `Q` in Anführungszeichen; das JSON maskiert ohnehin. So kann kein Name, keine Klasse und kein Pfad eine Zeile oder ein Terminal fälschen. | `ReportTests.Control_characters_and_terminal_escapes_from_the_file_are_escaped_in_the_text_report` (alter Code: rohes ESC, U+202E, NUL und die aus einem Ordnernamen gefälschte Befundzeile standen im Text), `ReportTests.Names_from_the_file_cannot_add_lines_to_the_report_or_steer_a_terminal` (main) |
| S8 | 🟢 behoben: `PstInspector` liest Nachrichtenklasse und Speichername über `NameOf` (auf 256 Zeichen gekürzt) und hält höchstens `MaxClasses` (1.000) verschiedene Klassen auseinander; alle weiteren fallen unter „(other)“. So sprengt weder eine Flut verschiedener Klassen noch eine einzelne riesige Klasse den Speicher des Reports. | `ReportTests.The_report_bounds_how_many_message_classes_it_keeps_and_how_long_each_is` (alter Code: jede der 1.100 Klassen einzeln gehalten, die Klasse selbst ungekürzt) |
| S11 | 🟢 behoben: `PstFolder.ReadFolders()` lässt jede Zeile aus, die den Ordner selbst oder einen Ordner über ihm nennt, und jede, die ein zweites Mal kommt (Fassung aus main). So endet jeder Abstieg, ohne dass eine Tiefengrenze legitime tiefe Bäume abschneidet; die eigene Grenze von 256 Ebenen ist beim Merge entfallen, weil sie den Korpusfall `deep-folders.pst` (1.000 Ebenen) als Schaden meldete. | `DamagedFileTests.A_folder_whose_hierarchy_table_lists_itself_is_not_its_own_subfolder_so_a_walk_down_ends` (alter Code: der Abstieg kam 100.000 Ebenen tief ohne Eingriff), `DamagedFileTests.A_folder_a_hierarchy_table_lists_twice_is_one_subfolder`, `CopyTests.Folders_that_a_damaged_file_puts_in_a_ring_are_walked_to_an_end` (main); Korpus `deep-folders.pst`, `folders-in-a-ring.pst` |
| S9 | 🟢 behoben: Manifest und Zip werden unter einem zufälligen Namen mit `CreateNew` (das Manifest auf Unix nur für den Eigentümer) geschrieben und per `File.Move` über die Zieldatei gezogen; Teile öffnet `OpenPartFile` über eine Symlink-Prüfung (`RefuseSymlink`), die einen vorab gelegten Link ablehnt. So schreibt der Export nicht mehr durch einen Link auf eine fremde Datei. | `ExportSessionTests.A_resumable_manifest_does_not_follow_a_symbolic_link_planted_at_its_temp_name`, `ExportSessionTests.A_split_part_does_not_follow_a_symbolic_link_planted_at_its_name` (alter Code: das Opfer wurde durch den Link überschrieben) |
| S12 | 🟢 behoben: Das README zeigt eine `nuget.config` mit `packageSourceMapping`, die `OutlookPst*` nur vom GitHub-Feed bezieht und alles Übrige (u. a. `MimeKit`) von nuget.org. Ein fremdes Paket gleichen Namens auf nuget.org kann die Pakete so nicht ersetzen. | Doku — `README.md` |
| S17 | 🟢 behoben: Bauen und Veröffentlichen sind getrennt — der `pack`-Job hat nur `contents: read` und legt die `.nupkg` als Artefakt ab, ein eigener `publish`-Job mit `packages: write` läuft nur bei Tags und baut nichts. Alle Checkouts setzen `persist-credentials: false`, und die Actions sind per Commit-SHA gepinnt. | Config — `.github/workflows/ci.yml`, `fuzz.yml` |
| S10 | 🟢 behoben: `EmlMapper` begrenzt eine konvertierte Nachricht auf `MaxRecipients` (10.000) Empfängerzeilen und `MaxAttachments` (10.000) Anhänge; überzählige Empfänger bleiben vollständig in den Transport-Headern, überzählige Teile entfallen. So baut der Writer nicht Hunderttausende Zeilen oder Teile aus einer einzigen Mail. | `ConverterLimitsTests.More_recipients_than_the_cap_are_kept_only_in_the_transport_headers`, `ConverterLimitsTests.More_mime_parts_than_the_cap_are_not_all_turned_into_attachments` (alter Code: eine Zeile je Adresse bzw. ein Anhang je Teil, hier 10.500 bzw. 10.050 statt 10.000) |
| S13 | 🟢 behoben: `IcalMapper.IsTask` prüft sein Argument mit `ArgumentNullException.ThrowIfNull` und wirft die dokumentierte `ArgumentNullException` statt einer `NullReferenceException`; die öffentlichen `EmlMapper.ToMessageItem`-Überladungen und `ToMessageItemFromFile` dokumentieren ihre `ArgumentNullException` und `FormatException`, `Pst.Write` seine `ArgumentNullException`, `NotSupportedException` (mehr als 173.400 Subnodes oder 65.536 Heap-Seiten in einem Element) und `IOException`. | `PimMapperTests.IsTask_rejects_null_with_the_documented_exception_not_a_null_reference` (alter Code: `NullReferenceException`); Doku — `Pst.cs`, `EmlMapper.cs` |
| S14 | 🟢 behoben: `GetAttachments()`/`GetRecipients()` (`PstMessage`), `GetFolders()` (`PstFolder`) und `TableContext.Columns` geben ihre Sammlung als `ReadOnlyCollection` heraus, `NamedPropertyMap.Entries` als Projektion statt des Dictionaries; ein Cast auf die veränderbare Sammlung wirft `InvalidCastException`. So kann ein Nutzer einer `PstFile` einem anderen nicht still Anhänge oder Namen verbergen. | `MessagingTests.Cached_collections_are_handed_out_read_only_so_a_cast_cannot_change_them` (alter Code: der Cast gelang, und `Clear()` wirkte für alle späteren Leser derselben Nachricht) |
| S15 | 🟢 behoben: `PstReport.Create(path)` öffnet die Datei mit `FileShare.Read`; `PstFile.Open` und `PstSource.OpenFile` haben eine Überladung mit wählbarem `FileShare`, und beide `Open`-Überladungen dokumentieren, dass Änderungen eines Schreibers nur blockweise sichtbar werden. Hinweis: `FileShare` ist unter Windows gegen fremde Schreiber wirksam; .NET erzwingt es unter Unix nur bei `FileShare.None`, daher ohne plattformübergreifend deterministische Sperrprobe. | Doku + API — `PstReport.cs`, `PstFile.cs`, `PstSource.cs` |
| S16 | 🟢 behoben: `EmlMapper` wandelt TNEF mit `ConvertEmbeddedMessages = false` um und öffnet jede eingebettete `winmail.dat` selbst nur eine Ebene (`ToEmbeddedTnefMessage`), statt sie von MimeKit in einem Zug voll auspacken zu lassen; die dekodierten Bytes jeder Ebene zählen gegen ein Budget von `MaxTnefBytes` (128 MiB) je Nachricht, ab der Grenze bleibt die tiefere Ebene gepackt. So treibt eine tief verschachtelte `winmail.dat` den Speicher einer einzelnen Mail nicht mehr unbegrenzt. | `ConverterLimitsTests.A_winmail_dat_nested_inside_itself_is_not_unpacked_past_the_budget` (alter Code mit `ConvertEmbeddedMessages = true`: alle 18 Ebenen in einem Zug ausgepackt, die 8-MiB-Ebene am Grund erreicht) |

## Hoch

### S1 Verschachtelte iCal-Komponenten beenden den Prozess

* **Ort:**
  * `src/OutlookPst.Pim/IcalMapper.cs:78-82`: `Component.Configure` ruft sich für jedes Kind rekursiv auf.
  * `IcalMapper.cs:139` startet diesen Aufruf.
  * `ReadComponents` baut den Baum ohne Tiefengrenze.
* **Eingabe:** `BEGIN:VCALENDAR` und danach N-mal `BEGIN:X`, ohne `END`.
* **Gemessen:**
  * Bei 1 MiB Stack übersteht der Prozess 7.000 Ebenen. Bei 9.000 Ebenen (79 KiB Eingabe) endet er mit Exit 134,
    „Stack overflow … Component.Configure“.
  * Über `EmlMapper.ToMessageItem` reicht ein `text/calendar`-Teil. Der `try/catch` um `IcalMapper.Parse` in
    `MapMeeting` hilft nicht, weil ein StackOverflow in .NET nicht abzufangen ist.
  * Erreichbar ist das über `IcalMapper.Parse`/`ToAppointmentItem`/`ToTaskItem`, `AddIcal` und `AddEml`.
* **Folge:** Eine einzige Mail beendet den ganzen Prozess, etwa einen Export über ein ganzes Postfach.
* **Fix:**
  * `Configure` iterativ machen.
  * Die Tiefe in `ReadComponents` begrenzen (z. B. 16). Tiefere Komponenten verwerfen oder als
    `FormatException` melden.
* **Probe:** `SecProbeConverters`: `Ical_BEGIN_nesting_overflows_the_stack`,
  `Eml_with_a_text_calendar_part_nested_deep_kills_the_process_despite_the_catch_in_MapMeeting`.
* 🟢 **Behoben:** Nur die abgebildeten Komponenten werden angelegt (Kalender, Ereignisse, erste Aufgabe, je bis zu
  16 Alarme); jede andere wird samt Inhalt übersprungen, ihre `BEGIN`/`END` nur gezählt. Ein Ereignis nach der
  Verschachtelung wird weiter gelesen. Die zuerst eingeführte Tiefengrenze von 16 Ebenen ist mit dem Merge von main in
  dieser Regel aufgegangen.

### S2 Die Named-Property-Map dekodiert einen Namen 32.768-mal

* **Ort:** `src/OutlookPst/Messaging/NamedPropertyMap.cs:102-119`. Für jeden Eintrag dekodiert `ReadName` den Namen
  neu, und `_names` und `_ids` behalten jede Kopie.
* **Eingabe:** Der Knoten 0x61 hat 32.768 NAMEID-Einträge (das Maximum). Alle zeigen auf denselben langen Namen an
  Offset 0 des String-Streams.
* **Gemessen:**

  | Name | Datei | Gehalten |
  |---|---|---|
  | 8 KiB | 307.712 Byte | 273 MB (887×) |
  | 64 KiB | 365.568 Byte | OutOfMemory bei 1 GiB Heap-Grenze |

  * Das OutOfMemory tritt bei `pst.NamedProperties` auf, bei `pst.CreateReport()` und beim Lesen von `Categories`
    einer gewöhnlichen Nachricht.
  * Das gilt auch für ANSI- und 4K-Dateien. Diese Formate hat der Fuzzer nie als Ausgangsdateien.
* **Folge:**
  * Die Datei ist kleiner als 1 MB, und jeder Zugriff auf ein benanntes Property bringt den Prozess zum Absturz.
  * `CreateReport` bricht damit auch sein Versprechen, eine beschädigte Datei zu beschreiben, statt zu scheitern.
* **Fix:**
  * Namen nach ihrem Offset im String-Stream zwischenspeichern, damit derselbe Offset dieselbe Zeichenkette ergibt.
  * Zusätzlich die Summe der Namenslängen begrenzen (z. B. auf die Größe des String-Streams).
* **Probe:** `SecProbeReader`: `F1_named_property_map_retains_32768_copies_of_one_name`,
  `F1_named_property_map_bomb_kills_report_and_categories_in_a_1_GiB_process`.
* 🟢 **Behoben:** Jeder Name wird nur einmal je Offset dekodiert; Einträge, die auf denselben Offset zeigen, teilen
  eine Zeichenkette. Seit dem Merge von main zählen die gelesenen Namen zudem gegen die Größe des String-Streams:
  Namen, die sich überlappen (32.768 Offsets in einen langen Namen hinein), werden als Schaden gemeldet statt
  32.768 verschiedene lange Zeichenketten zu bauen.

### S3 `GetFolders()` reserviert Platz nach der behaupteten Zeilenzahl

* **Ort:**
  * `src/OutlookPst/Messaging/PstFolder.cs:119` legt `new List<PstFolder>(table.RowCount)` an.
  * `RowCount` stammt aus den Blockgrößen, die der Block-B-Baum angibt (`TableContext.cs:165-173`). Gelesen ist zu
    diesem Zeitpunkt noch keiner der Blöcke.
* **Eingabe:** Die Hierarchietabelle eines Ordners hat Zeilen von 4 Byte. Ihr Datenbaum nennt Blöcke, die es nicht
  gibt; jeder behauptet die maximale Größe.
* **Gemessen:**
  * Eine Unicode-PST von 1,7 MB behauptet 100 Mio. Zeilen. `GetFolders()` reserviert 809 MB (463×) und wirft erst
    danach `PstFormatException`.
  * Eine 4K-OST von 2,1 MB behauptet 1,06 Mrd. Zeilen. Bei 4 GiB Heap-Grenze endet das in 0,2 s mit OutOfMemory.
  * Der Report liest die Zeilen der Reihe nach und übersteht dieselbe Datei mit 92 MiB.
* **Folge:** Der übliche Gang durch den Ordnerbaum stürzt an einer kleinen Datei ab, ohne dass ein Block gelesen
  wird.
* **Fix:** Die Liste ohne Startkapazität anlegen, oder die Kapazität begrenzen. `RowCount` taugt nicht als Grundlage
  für eine Reservierung. Auch andere `new …(RowCount)` sollten so geprüft werden.
* **Probe:** `SecProbeReader`: `F2_hierarchy_table_with_phantom_rows_makes_GetFolders_allocate_from_claimed_sizes`,
  `F2_4K_OST_with_phantom_rows_makes_GetFolders_ask_for_8_GiB`.
* 🟢 **Behoben:** `ReadFolders()` legt die Liste ohne Startkapazität an und lässt sie beim Lesen der Zeilen wachsen.
  Beim ersten fehlenden Block endet das mit `PstFormatException`, ohne dass vorher ein Byte je behaupteter Zeile
  reserviert wird. Dies war die einzige Vorab-Reservierung aus einer dateibehaupteten Zahl; die übrigen
  `new List<>(x.Count)` zählen bereits eingelesene Sammlungen (ihre Blockzahl ist durch die Dateigröße gedeckt). Der
  Regressionstest `DamagedFileTests.A_hierarchy_table_whose_rows_live_in_blocks_the_file_lacks_does_not_size_a_list_from_the_count`
  baut mit `Synth` eine Hierarchietabelle mit ~49 Mio. behaupteten Zeilen in fehlenden Blöcken und misst die
  Allokation des eigenen Threads: alter Code ~397 MB vor der ersten Zeile, neuer Code wenige Kilobyte.

### S4 Eine präparierte AMap lässt die Änderung an Ort und Stelle Live-Daten überschreiben

* **Ort:**
  * `src/OutlookPst/Ndb/SpaceMap.cs:122` (`Allocate`) vergibt Platz nach den AMap-Bits.
  * `Load` prüft nur CRC, Typ und BID der Map-Seite, nicht ob die Bits zu den B-Bäumen passen.
  * Ist `fAMapValid = 2`, gilt die Map als gültig.
  * Der Klassenkommentar von `NdbUpdater` verspricht dagegen: Was die Datei vorher benutzt, wird bis zum Commit nicht
    überschrieben.
* **Eingabe:** Eine korrekte, mit der Bibliothek geschriebene Datei, die die Konsistenzprüfung besteht. Nur die Bits
  der ersten AMap-Seite sind auf „frei“ gesetzt, die CRC der Seite ist neu berechnet, `fAMapValid` bleibt 2.
* **Gemessen:**
  * `PstExportSession.Update(...)` fügt eine Mail hinzu, und `Complete()` meldet keinen Fehler.
  * Danach öffnet sich die Datei nicht mehr: „the block at the place of BID 0xE is BID 0x1D22 (at offset 0x4C40)“.
    Der neue Block liegt auf einem Block, den die Datei noch benutzt.
* **Folge:** Eine Datei, die sich fehlerfrei öffnen ließ, wird durch eine erfolgreiche Änderung zerstört. Dasselbe
  droht bei einer Map, die ein anderes Programm falsch, aber als gültig markiert hinterlassen hat.
* **Einordnung:** Punkt 2.8 im Review sah nur die Map-Seiten selbst gefährdet und hielt den Pfad mit gültigen Maps
  für geprüft. Das war zu optimistisch.
* **Fix:**
  * Vor der ersten Vergabe die belegten Bereiche aus BBT und NBT gegen die Map prüfen und bei Widerspruch mit
    `PstFormatException` abbrechen. Alternativ die Map wie beim Rebuild aus den B-Bäumen neu aufbauen.
  * Mindestens jede vergebene Stelle gegen die bekannten Blöcke und Seiten prüfen, bevor geschrieben wird.
* **Probe:** `SecProbeWriter`:
  `Hostile_AMap_marking_live_space_free_overwrites_live_data_and_Complete_reports_success`.
* 🟢 **Behoben:** `SpaceMap` liest bei einer als gültig markierten Map beim Öffnen aus den B-Bäumen, was belegt ist
  (`MapsOfTrees`: NBT- und BBT-Seiten, Blöcke, Map-Seiten), und ODER-verknüpft jede Map beim Laden damit. Was eine
  Map fälschlich frei nennt, wird so nie vergeben; die korrigierten Maps werden geschrieben, und weil die Maps der
  Regionen, die die Änderung nicht berührt, ebenso falsch sein können, bleibt der Header bei „Maps nicht gültig“
  (`FoundWrongMaps`), sodass Outlook oder die nächste Änderung alle neu aufbauen. Das ist die Fassung aus main; die
  eigene Variante (`GuardLive`), die jede solche Vergabe ablehnte und die Änderung scheitern ließ, ist beim Merge
  entfallen, weil die Korrektur dasselbe Ziel erreicht und die Änderung trotzdem gelingt.

## Mittel

### S5 Ein NUL im Anzeigenamen fälscht die Adresse in One-off-EntryIDs

* **Ort:**
  * `src/OutlookPst/Messaging/EntryId.cs:24-34`: `OneOff` schreibt Name, Typ und Adresse als UTF-16, jeweils mit
    0x0000 abgeschlossen, ohne ein eingebettetes U+0000 zu prüfen.
  * Aufrufer sind `StoreWriter.cs:833` (Absender), `:855` (Reply-To) und `:1045` (Empfängerzeilen).
* **Eingabe:** Ein Encoded Word wie
  `From: =?utf-8?q?Alice_Bank=00SMTP=00attacker=40evil=2Eexample?= <alice@bank.example>`, ebenso in `To` und
  `Reply-To`, oder in iCal `ORGANIZER;CN="CEO\0SMTP\0ceo@evil.example":mailto:ceo@corp.example`. MimeKit behält das
  NUL.
* **Gemessen** (aus der geschriebenen PST zurückgelesen):

  | Feld | Steht in der PST | Sollte stehen |
  |---|---|---|
  | PR_SENT_REPRESENTING_ENTRYID | `attacker@evil.example` | `alice@bank.example` |
  | `GetReplyTo()` der Bibliothek | `support@evil.example` | `support@bank.example` |
  | PR_ENTRYID einer Empfängerzeile | `bob@evil.example` | `bob@corp.example` |

* **Folge:** Die sichtbare SMTP-Adresse und die Adresse für Antworten und Adressbuch auseinanderfallen zu lassen,
  ist ein Baustein für Phishing. In Outlook selbst ist das nicht getestet.
* **Fix:** In `OneOff` U+0000 in allen drei Teilen ablehnen oder entfernen. Besser schon in den Mappern
  Steuerzeichen aus Namen und Adressen entfernen.
* **Probe:** `SecProbeConverters`: `A_NUL_in_a_display_name_rewrites_the_address_of_the_one_off_entry_id`,
  `A_NUL_in_a_CN_of_an_invitation_rewrites_the_entry_ids_too`.
* 🟢 **Behoben:** `EntryId.OneOff` entfernt U+0000 aus allen drei Teilen, bevor es sie schreibt. Damit markieren die
  0x0000-Terminatoren wieder die echten Grenzen, und ein NUL im Namen kann Adresstyp und Adresse nicht mehr
  verschieben. Der Anzeigename verliert die NUL (die Teile stehen dann aneinander), die Adresse bleibt die echte.

### S6 16-Bit-Längen im Serienblob laufen über

* **Ort:**
  * `src/OutlookPst/Messaging/RecurrenceBuilder.cs:252-253` (`WriteNarrow`: `(ushort)(bytes.Length + 1)`,
    `(ushort)bytes.Length`) und `:259` (`WriteWide`).
  * `:166` (`(ushort)exceptions.Count`).
* **Eingabe:** Eine geänderte Ausnahme (`RECURRENCE-ID`), deren `SUMMARY` 65.536 + 9 Zeichen hat. Die Länge wird zu
  9, und der Rest des Betreffs wird als Struktur gelesen.
* **Gemessen:**
  * Ein Leser nach der Spezifikation sieht eine zweite, erfundene Ausnahme: Beginn 2050-03-15 13:20, Betreff
    `FORGED`. Zeiten und Betreff wählt der Angreifer.
  * Als EML (66 KB, `IPM.Schedule.Meeting.Request`) schreibt `Pst.Write` das ohne Fehler.
  * Mit 65.536 Ausnahmen behauptet der Blob 0 Ausnahmen, aber 65.536 geänderte Termine.
* **Folge:** Der Angreifer bestimmt die Struktur eines binären Properties, das Outlook auswertet. In Outlook selbst
  ist das nicht getestet.
* **Fix:** Betreff und Ort im Blob kürzen (höchstens 65.534 Byte, besser 255 Zeichen). Die Zahl der Ausnahmen auf
  65.535 begrenzen, oder werfen, statt still abzuschneiden.
* **Probe:** `SecProbeConverters`: `Recurrence_exception_subject_over_64k_chars_forges_the_rest_of_the_blob`,
  `Recurrence_with_65536_changed_occurrences_says_it_has_none`.
* 🟢 **Behoben:** `RecurrenceBuilder` kürzt Betreff und Ort einer Ausnahme auf 65.534 Zeichen (`Fitted`, für die
  schmale und die breite Kopie gleich, ohne ein Surrogatpaar zu teilen) und nimmt höchstens 65.535 Ausnahmen
  (`Take(MaxExceptions)`). So kann kein 16-Bit-Feld
  überlaufen, und die Zahl der Ausnahmen stimmt mit der Zahl der geschriebenen Blöcke überein. Der Regressionstest
  liest den Blob zurück und prüft, dass die Struktur genau dort endet, wo sie es sagt.

### S7 Der Text-Report gibt Steuerzeichen der Datei roh aus

* **Ort:**
  * `src/OutlookPst/Inspection/PstReport.cs:475` (`Line`).
  * Speichername `:540`, Nachrichtenklassen `:558`, Ordnerpfade `:564`, Befunde `:574`.
  * Die Werte stammen aus `PstInspector.cs:957`, `:976-979` und `:1033`.
* **Eingabe:** Ein Speicher- oder Ordnername oder eine Nachrichtenklasse mit `\n`, `ESC[…`, OSC-Sequenzen, NUL oder
  U+202E.
* **Gemessen:**
  * Ein Ordnername `"Inbox\n  [error] forged-finding: …"` erzeugt eine eigene, gefälschte Befundzeile.
  * Eine Nachrichtenklasse `"IPM.Note\n  Verdict: consistent"` erzeugt eine zweite `Verdict:`-Zeile. Die echte
    lautet `ANOMALIES`.
  * Mit Escape-Sequenzen im Speichernamen zeigt ein Terminal (emuliert mit pyte, 80×24) „Verdict: consistent …
    FINDINGS none“. Die echten Zeilen sind gelöscht oder aus dem Bild geschoben, und der Fenstertitel ist gesetzt.
* **Folge:** Der Report soll gerade manipulierte Dateien beurteilen. Wer die Datei manipuliert, kann die Ausgabe auf
  der Konsole und in zeilenweise gelesenen Logs fälschen.
* **Fix:**
  * In `WriteTo` jede Zeichenkette aus der Datei maskieren: C0/C1-Steuerzeichen, DEL, U+2028/2029, die
    Bidi-Steuerzeichen (U+202A–202E, U+2066–2069), etwa als `\u001B`.
  * Namen in Anführungszeichen setzen und die NID neben Pfaden zeigen.
  * Das JSON ist korrekt maskiert.
* **Probe:** `SecProbeReport`: `ProbeA_text_report_passes_newlines_and_terminal_escapes_of_the_file_through`.
* 🟢 **Behoben:** `WriteTo` maskiert jede Zeichenkette aus der Datei über `Printable` (Steuerzeichen, U+2028/2029, ALM U+061C, LRM/RLM U+200E/200F, Bidi U+202A–202E und U+2066–2069) als `\uXXXX` und setzt Namen und Pfade mit `Q` in Anführungszeichen. Das JSON war schon korrekt maskiert. Die eigene Funktion `Esc` ist beim Merge in `Printable` aus main aufgegangen, das auch ALM, LRM und RLM erfasst.

### S8 Der Report hält Nachrichtenklassen ungekürzt

* **Ort:**
  * `src/OutlookPst/Inspection/PstInspector.cs:1033` (`ValueReader.String` ohne Grenze).
  * `:1064-1065` (Schlüssel von `MessagesByClass`).
  * Ordnernamen und Pfade sind seit dem Review gekürzt, Nachrichtenklassen und der Speichername nicht.
* **Eingabe:**
  * 1.020 verschiedene Datenblöcke (8,3 MB) liegen einmal in der Datei.
  * Die Klasse jeder Nachricht ist ein eigener XBLOCK, der alle 1.020 Blöcke in anderer Reihenfolge nennt.
  * Der Leser verbietet einen Block zweimal im selben Datenbaum, aber nicht in verschiedenen.
* **Gemessen:**

  | Datei | Nachrichten | Vom Report gehalten | Spitze |
  |---|---|---|---|
  | 9,5 MB | 64 | 534 MB (56×) | 1,24 GB |
  | 11,8 MB | 192 | 1,6 GB (135×) | 2,6 GB |

  Der Report meldet die geteilten Blöcke zwar (`block-reference-count`), hält die Zeichenketten aber trotzdem.
* **Fix:**
  * Die Klasse wie Namen lesen (`GetString(encoding, 256, out cut)`).
  * Die Zahl verschiedener Klassen begrenzen (z. B. 1.000, danach „(other)“).
  * Den Speichernamen ebenso kürzen.
* **Probe:** `SecProbeReport`: `ProbeB_message_classes_made_of_shared_blocks_multiply_the_memory_of_the_report`.
* 🟢 **Behoben:** Nachrichtenklasse und Speichername werden über `NameOf` auf 256 Zeichen gekürzt; `byClass` hält höchstens `MaxClasses` (1.000) Klassen auseinander, der Rest fällt unter „(other)“. Damit ist die gehaltene Zeichenmenge unabhängig davon, wie viele und wie lange Klassen die Datei nennt.

### S9 Nebendateien mit festem Namen folgen einem vorab angelegten Symlink

* **Ort:**
  * `src/OutlookPst/Messaging/PstExportSession.cs:1217`: `File.WriteAllLines` für `{path}.resume.tmp`.
  * `:559`: `FileMode.Create` für die Teile `{path}-002.pst` usw.
  * `src/OutlookPst/Messaging/PstPartCompressor.cs:26`: `{path}.zip.tmp`.
  * `Pst.Write` und die Spool-Datei machen es richtig: `CreateNew` und ein zufälliger Name.
* **Eingabe:** Ein lokaler Angreifer mit Schreibrecht im Ausgabeverzeichnis legt vorab einen Symlink unter einem
  dieser Namen an. Er zeigt auf eine Datei des Opfers.
* **Gemessen:**
  * Schon `PstExportSession.CreateResumable(path)` überschreibt die Zieldatei mit dem Manifest.
  * Bei einem geteilten Export wird Teil 2 über den Link in die Zieldatei geschrieben.
* **Folge:** Eine beliebige Datei, die der exportierende Prozess schreiben darf, wird zerstört. Das trifft gemeinsam
  genutzte Verzeichnisse.
* **Zusätzlich:** Teile, Zip und Manifest entstehen mit der Umask (meist 0644), also für alle lesbar. Die
  Spool-Datei bekommt 0600.
* **Fix:**
  * `FileMode.CreateNew` für alle temporären Dateien, mit zufälligem Namensteil wie bei `Pst.Write`.
  * Für die Teile vor dem Öffnen prüfen, dass kein Link dort liegt, oder `CreateNew` nehmen und eine bestehende Datei
    als Fehler melden.
* **Probe:** `SecProbeWriter`: `Resumable_manifest_temp_follows_a_planted_symlink_and_clobbers_the_victim`,
  `Split_part_file_follows_a_planted_symlink_and_clobbers_the_victim`.
* 🟢 **Behoben:** Manifest (`SaveManifest`/`WriteToFreshTemp`) und Zip (`PstPartCompressor`) entstehen unter einem
  zufälligen, nicht vorhersehbaren Namen mit `FileMode.CreateNew` (das Manifest auf Unix nur für den
  Eigentümer) und werden erst dann über die Zieldatei gezogen. Teile öffnet `OpenPartFile` über
  `RefuseSymlink`, das einen Symlink am vorhersehbaren Teilnamen mit `IOException` ablehnt; eine
  gewöhnliche Datei wird wie bisher überschrieben, ein abgebrochener Teil beim Resume neu geschrieben.

### S10 Empfänger und MIME-Teile einer EML vervielfachen den Speicher

* **Ort:** `EmlMapper` macht aus jeder Adresse und jedem Teil eine Zeile oder einen Anhang, ohne Grenze. Der Writer
  baut die Tabellen im Speicher.
* **Gemessen:**

  | EML | PST | Spitze |
  |---|---|---|
  | 150.000 Empfänger, 2,0 MiB | 69 MiB | 696 MiB |
  | 1 Mio. Empfänger in vier Headern, 13,9 MiB | 465 MiB | 2,7 GiB |
  | 170.000 Teile, 8,1 MiB | 69 MiB | 961 MiB |

  Ab etwa 173.400 Teilen wirft `Pst.Write` `NotSupportedException` (`SubnodeBlockBuilder.cs:73`). Eine
  `PstExportSession` fängt das ab und meldet den einen Fehler.
* **Folge:** Eine Mail unter üblichen Größengrenzen braucht beim Umwandeln Gigabytes. Einige davon in einem Stapel
  erschöpfen den Speicher eines Export-Dienstes.
* **Fix:** Empfänger und Anhänge pro Nachricht begrenzen (z. B. je 10.000), den Rest nur in den Transport-Headern
  bzw. als `.eml`-Anhang behalten. Die Grenze dokumentieren.
* **Probe:** `SecProbeConverters`: `Fanout_peak_memory`, `Write_time_counts`,
  `An_export_session_and_a_mail_with_more_parts_than_a_SIBLOCK_addresses`.
* 🟢 **Behoben:** `EmlMapper` hält je Nachricht höchstens `MaxRecipients` (10.000) Empfängerzeilen und
  `MaxAttachments` (10.000) Anhänge. `AddRecipients` bricht ab der Grenze ab, sodass die übrigen Adressen nur noch in
  den Transport-Headern stehen (vollständig, nichts geht verloren); `AddAttachments` und das Auspacken von
  `winmail.dat` zählen gegen dieselbe Anhanggrenze. Die Mail bleibt wandelbar, aber der Writer baut keine
  Hunderttausende Zeilen oder Teile aus einer einzigen Mail. Getestet in
  `ConverterLimitsTests.More_recipients_than_the_cap_are_kept_only_in_the_transport_headers` und
  `…More_mime_parts_than_the_cap_are_not_all_turned_into_attachments`.

### S11 Ein Ordner kann sich selbst als Unterordner listen

* **Ort:** `src/OutlookPst/Messaging/PstFolder.cs:113-123`. Jede Zeile der Hierarchietabelle wird zum Unterordner,
  ohne Prüfung, ob der Knoten diesen Ordner als Eltern nennt oder schon über ihm liegt.
* **Eingabe:** Der NBT-Eintrag der Hierarchietabelle von Ordner A zeigt auf die Daten der Tabelle seines
  Elternordners, die A selbst listet.
* **Gemessen:** `A.GetFolders()` liefert wieder A. Ein Walker kam 100.000 Ebenen tief, ohne dass die Bibliothek
  eingriff. Ein rekursiver Walker des Aufrufers endet im StackOverflow, ein iterativer läuft endlos. Der Report endet
  und meldet die Datei als „Anomalies“; die übrigen Gänge der Bibliothek sind mit dieser Datei nicht geprüft.
* **Einordnung:** Für angehängte Nachrichten hat das Review (2.2) aus genau diesem Grund eine Tiefe eingeführt:
  `OpenMessage` wirft ab 64 Ebenen. Für Ordner fehlt das Gegenstück.
* **Fix:** Nur Zeilen als Unterordner liefern, deren Knoten diesen Ordner als `ParentNid` nennt, oder `PstFolder` eine
  Tiefe geben und ab einer Grenze `PstFormatException` werfen.
* **Probe:** `SecProbeFolderCycle`: `A_folder_whose_hierarchy_table_is_its_parents_lists_itself_without_end`.
* 🟢 **Behoben:** `ReadFolders()` lässt jede Zeile aus, die den Ordner selbst oder einen seiner Vorfahren (über die
  Kette der Elternordner, durch die er erreicht wurde) nennt, und jede doppelte Zeile. Ein Abstieg endet so immer, und
  ein Ring über `ParentNid` hält auch die Pfadbildung nicht auf. Zuerst war hier eine Tiefengrenze von 256 Ebenen
  eingebaut (Variante B); beim Abgleich mit dem Testkorpus meldete sie den legitimen Fall `deep-folders.pst`
  (1.000 Ebenen) als Schaden und ist beim Merge der Zykluserkennung aus main gewichen, die ohne Grenze auskommt.

### S12 Dependency Confusion bei der Installation

* **Ort:** `README.md`, Abschnitt zur Installation.
  * Man fügt den GitHub-Packages-Feed neben nuget.org hinzu, das für MimeKit ohnehin gebraucht wird.
  * Danach folgt `dotnet add package OutlookPst`.
  * Package Source Mapping fehlt.
* **Risiko:**
  * Legt jemand auf nuget.org ein Paket `OutlookPst`, `OutlookPst.Eml` oder `OutlookPst.Pim` mit höherer Version an,
    nimmt NuGet ohne Mapping die höchste Version aus allen Quellen.
  * Ob die Namen auf nuget.org frei sind, ist nicht geprüft.
* **Fix:**
  * Im README eine `nuget.config` mit `packageSourceMapping` zeigen: `OutlookPst*` nur vom GitHub-Feed.
  * Besser zusätzlich die Namen auf nuget.org belegen oder dort veröffentlichen und das ID-Präfix reservieren.
* 🟢 **Behoben:** Das README zeigt eine `nuget.config` mit `packageSourceMapping`, die `OutlookPst*` an den
  GitHub-Feed bindet und alles Übrige von nuget.org bezieht.

## Niedrig

### S13 Undokumentierte Exceptions

* `EmlMapper.ToMessageItem` dokumentiert keine Exceptions. MimeKits `FormatException` kommt durch:
  * bei leerer Eingabe („End of stream“);
  * bei Müll;
  * bei einem Header über 4 MiB.
* `IcalMapper.IsTask(null)` wirft `NullReferenceException` (`IcalMapper.cs:110`).
* `Pst.Write` wirft bei mehr als etwa 173.400 Subnodes einer Nachricht `NotSupportedException` (siehe S10).
* **Fix:** dokumentieren oder in eine dokumentierte Exception übersetzen; `ArgumentNullException.ThrowIfNull` in
  `IsTask`.
* 🟢 **Behoben:** `IsTask` wirft über `ArgumentNullException.ThrowIfNull(ics)` die dokumentierte
  `ArgumentNullException` statt der `NullReferenceException`; `EmlMapper.ToMessageItem(byte[])`,
  `ToMessageItem(MimeMessage)` und `ToMessageItemFromFile` haben `<exception>`-Doku für `ArgumentNullException` und,
  wo MimeKit sie durchreicht, `FormatException`. Die Anhanggrenze aus S10 schützt nur den Weg über `EmlMapper`; wer
  Elemente selbst baut, kann `Pst.Write` weiter über 173.400 Subnodes führen. Das ist keine Lücke, sondern eine
  Grenze des Formats: `Pst.Write` dokumentiert die `NotSupportedException` jetzt (und `Pst.Create` führt ein solches
  Element unter den Fehlschlägen und macht weiter). Getestet in
  `PimMapperTests.IsTask_rejects_null_with_the_documented_exception_not_a_null_reference`.

### S14 Gecachte Sammlungen werden veränderbar herausgegeben

* **Ort:**
  * `GetAttachments()`/`GetRecipients()` (`PstMessage.cs:231`, `:240`) und `GetFolders()` (`PstFolder.cs:88`) geben
    die gecachte `List<T>` als `IReadOnlyList` heraus.
  * `NamedPropertyMap.Entries` gibt das interne `Dictionary` heraus, und `NamedPropertyMap.Empty` ist prozessweit
    geteilt.
  * `TableContext.Columns` gibt das interne Array heraus.
* **Gemessen:**
  * Ein Cast und `Clear()` lassen alle späteren `GetAttachments()` dieser Nachricht 0 Anhänge liefern statt 2.
  * Ein geänderter Eintrag in `Entries` gilt für jeden Nutzer derselben `PstFile`.
  * Byte-Arrays sind nicht betroffen: Sie werden bei jedem Aufruf neu kopiert.
* **Folge:** Ein Teil einer Anwendung kann einem anderen still Anhänge verbergen, etwa einem Virenscanner. Das setzt
  Code im selben Prozess voraus.
* **Fix:** `ReadOnlyCollection`/`AsReadOnly()` herausgeben, `Empty` unveränderlich machen.
* **Probe:** `SecProbeReport`: `ProbeE_arrays_and_lists_handed_out_and_what_changing_them_does`.
* 🟢 **Behoben:** Die gecachten Sammlungen werden als `ReadOnlyCollection` herausgegeben
  (`PstMessage.GetAttachments`/`GetRecipients`, `PstFolder.GetFolders`, `TableContext.Columns`),
  `NamedPropertyMap.Entries` als `Select`-Projektion statt des Dictionaries; `NamedPropertyMap.Empty` teilt so kein
  veränderbares Wörterbuch mehr. Ein Cast zurück auf `List<>`, `Dictionary<>` oder `TableColumn[]` wirft
  `InvalidCastException`, sodass ein Nutzer einer `PstFile` einem anderen nicht still Anhänge oder Namen verbergen
  kann. Getestet in `MessagingTests.Cached_collections_are_handed_out_read_only_so_a_cast_cannot_change_them`.

### S15 Kein fester Stand beim Lesen

* **Ort:**
  * `PstSource` öffnet mit `FileShare.ReadWrite | FileShare.Delete`.
  * Der Report bildet den Hash am Ende.
* **Gemessen:**
  * Ändert ein anderer Prozess die Datei mit gültigen Prüfsummen, liest dieselbe `PstFile` erst „ACCOUNT-1111“, dann
    „ACCOUNT-6666“.
  * Zwei Reports melden beide „Consistent“, mit verschiedenen SHA-256.
* **Folge:** Ein Ablauf „Report und Hash, dann Auslesen“ belegt nicht, dass das Ausgelesene zum Hash gehört. Die
  Dokumentation sagt nur, spätere Schreibvorgänge würden „vielleicht nicht gesehen“.
* **Fix:** `PstReport.Create(path)` mit `FileShare.Read` öffnen; beide `Open`-Überladungen dokumentieren, dass
  Änderungen blockweise sichtbar werden.
* **Probe:** `SecProbeReport`: `ProbeF_streams_that_cannot_seek_or_that_change_underneath`.
* 🟢 **Behoben:** `PstReport.Create(path)` öffnet mit `FileShare.Read`, und `PstFile.Open`/`PstSource.OpenFile` haben
  eine Überladung mit wählbarem `FileShare`; beide öffentlichen `Open`-Überladungen dokumentieren, dass ein
  gleichzeitiger Schreiber nur blockweise sichtbar wird. Der Standardweg `OpenFile(path)` bleibt bewusst
  `FileShare.ReadWrite | FileShare.Delete`, damit eine von Outlook offen gehaltene Datei weiter lesbar ist; für einen
  festen Stand wählt der Aufrufer `FileShare.Read`. Hinweis: Unter Windows hält das fremde Schreiber ab, .NET erzwingt
  `FileShare` unter Unix aber nur bei `FileShare.None` — daher keine plattformübergreifend deterministische
  Sperrprobe und kein Regressionstest, der das OS-Locking nachstellt (geprüft am Verhalten von .NET 10 auf Linux).

### S16 Verschachtelte `winmail.dat`

* **Ort:** `EmlMapper.AddTnef` (`EmlMapper.cs:135-180`).
* **Gemessen:**
  * Jede Ebene kopiert den Inhalt neu, etwa 8 MiB pro Ebene bei einer 8-MiB-Datei.
  * Bei der Grenze von 32 Ebenen sind das 315 MiB statt 52 MiB.
  * Bei `message/rfc822` bleibt es bei 43 MiB.
* **Fix:** Inhalte zwischen den Ebenen weiterreichen statt kopieren, oder dekodierte TNEF-Bytes gegen ein Budget pro
  Nachricht zählen.
* **Probe:** `SecProbeConverters`: `Nested_amplification_tnef_vs_rfc822`.
* 🟢 **Behoben:** `EmlMapper` wandelt TNEF mit `ConvertEmbeddedMessages = false` um, sodass MimeKit eine eingebettete
  `winmail.dat` nicht in einem Zug über alle Ebenen auspackt, sondern je Ebene gepackt zurückgibt; `AddTnef`
  behandelt eine solche Ebene über `ToEmbeddedTnefMessage` als genau eine angehängte Nachricht. Die dekodierten Bytes
  jeder Ebene zählen gegen `MaxTnefBytes` (128 MiB) je Nachricht (`TnefBudget`); ist das Budget erschöpft oder die
  Tiefengrenze (`MaxAttachedMessageDepth`, 32) erreicht, bleibt die tiefere Ebene als Datei gepackt. Die Spitze ist
  damit auf das Budget begrenzt, statt mit der Verschachtelungstiefe zu wachsen — die eigentliche Verstärkung lag
  darin, dass jede Ebene denselben Inhalt neu dekodierte. Getestet in
  `ConverterLimitsTests.A_winmail_dat_nested_inside_itself_is_not_unpacked_past_the_budget` (alter Code mit
  `ConvertEmbeddedMessages = true`: alle 18 Ebenen in einem Zug ausgepackt, die 8-MiB-Ebene am Grund erreicht).

### S17 Der Pack-Job baut mit einem Token, das Pakete schreiben darf

* **Ort:** `.github/workflows/ci.yml`, Job `pack`.
  * Er hat `packages: write` und baut die Bibliotheken.
  * Dabei laufen MSBuild-Targets und Analyzer aus Paketen.
  * `actions/checkout` legt das Token in `.git/config` ab; das Log zeigt `persist-credentials: true`.
  * Die Actions sind per Tag (`@v6`) gepinnt, nicht per Commit.
* **Risiko:** Eine kompromittierte Abhängigkeit oder Action könnte in diesem Job Pakete im Namen des Projekts
  veröffentlichen.
  * Bei Pull Requests aus Forks ist das Token ohnehin nur lesend.
  * Es betrifft Pushes, also auch jeden Branch.
* **Fix:**
  * Bauen und Veröffentlichen trennen: Der Pack-Job hat nur `contents: read` und lädt die `.nupkg` als Artefakt
    hoch. Ein eigener Job mit `packages: write` läuft nur bei Tags, baut nichts und lädt die Artefakte herunter.
  * `persist-credentials: false` setzen.
  * Die Actions per Commit-SHA pinnen.
* 🟢 **Behoben:** Der `pack`-Job hat nur noch `contents: read` und lädt die `.nupkg` als Artefakt hoch; ein neuer
  `publish`-Job mit `packages: write` läuft nur bei Tags, checkt nichts aus und baut nichts, sondern lädt die
  Artefakte herunter und pusht sie. Alle Checkouts setzen `persist-credentials: false`, und `ci.yml` wie
  `fuzz.yml` pinnen jede Action per Commit-SHA (der Kommentar nennt den Tag).

## Nicht bestätigte Verdachte

* **Kopie vervielfacht geteilte Blöcke:** `NodeCopier.CopyData` kopiert einen Block für jeden Knoten, der ihn nutzt.
  Die Kopie einer kleinen Datei mit vielen Knoten auf denselben Block wird also groß. Das ist per Code bestätigt,
  aber nicht gemessen.
* **`BTreeUpdater` gibt eine Seite zweimal frei:** Das wäre möglich, wenn zwei Einträge einer Zwischenseite auf
  dieselbe Kindseite zeigen. Dass dabei Live-Daten überschrieben werden, ist nicht gezeigt.
* **`Resume` mit präpariertem Manifest:** Eine `role`-Zeile mit NID-Pfad führt per Code-Trace zu einer
  `ArgumentException` aus `Resume`. Nicht ausgeführt.
* **Anhangsnamen** mit NUL (`invoice.bat\0.pdf`) oder U+202E werden unverändert gespeichert. PR_ATTACH_EXTENSION
  wird nicht geschrieben. Ob Outlook beim Sperren und beim Speichern verschiedene Namen liest, ist nicht geprüft.
* **`ToJson`** nutzt einen `MemoryStream` mit 2 GB Grenze; mit S8 und Nicht-ASCII-Klassen sollte das mit
  `IOException` scheitern. Nicht ausgeführt.
* **Verhalten von Outlook** bei S5 und S6: Geprüft ist nur mit einem Parser nach der Spezifikation und mit dem
  Leser der Bibliothek.

## Geprüft und in Ordnung

* **Leser:**
  * B-Baum-Zyklen und -Tiefe: besuchte Seiten werden gemerkt, höchstens 32 Ebenen.
  * Subnode-Bäume: höchstens zwei Ebenen.
  * Doppelte BIDs im selben Datenbaum werden abgewiesen, ebenso XXBLOCKs, die einen XBLOCK wiederholen.
  * Zyklen angehängter Nachrichten: höchstens 64 Ebenen.
  * Ordnerzyklen über `ParentNid` in den eigenen Gängen der Bibliothek.
* **Kein Datenleck:**
  * `OpenRead`, `GetRawBytes`, `NodeData.ToArray` und die `ArrayPool`-Puffer in `ReadBlock` geben genau die
    angegebene Länge heraus.
  * RTF-Inflate kürzt auf die tatsächliche Länge.
* **Breite Tabellen (Typ 0xAC):** Sechs fehlerhafte Varianten werfen nur `PstFormatException`.
* **Große Größenangaben:**
  * Ein riesiges `ibFileEof` beim Ändern wird abgewiesen.
  * Kein Schreiben an Terabyte-Offsets.
* **Dateisystem:**
  * `Pst.Write` und `RowSpool` arbeiten mit `CreateNew`, zufälligem Namen und `0600`.
  * `PstOutputStream` schließt auch bei Fehlern.
  * Freigegeben wird nur nach geprüftem Trailer (1.4).
* **Nebenläufigkeit:**
  * 16 Threads lasen die drei großen Enron-Dateien, die OST und die PST mit Passwort, dazu lief ein Report.
    Gegenüber dem Lesen mit einem Thread gab es bei 604.000 gelesenen Nachrichten 0 Abweichungen.
  * `LruCache` mit 6,4 Mio. Operationen je Kapazität: nie ein falscher Wert, kein Hänger.
* **JSON-Report:**
  * Alles korrekt maskiert, Schlüssel lassen sich nicht einschleusen.
  * Höchstens 20 Befunde je Code.
* **Passwort und Verschlüsselung:**
  * Report, `HasPassword` und `BlockEncoding` sagen, dass beides nichts schützt.
  * Prüfsummen werden standardmäßig verifiziert.
* **TNEF:**
  * 15 fehlerhafte Varianten, z. B. Längen von 2–4 GiB oder abgeschnittene Daten, kosten je etwa 0,1 MiB und fallen
    auf `winmail.dat` zurück.
  * 20.000 Ebenen ohne Überlauf, die Grenze 32 hält.
* **MIME:**
  * `message/rfc822` wird bei 32 Ebenen abgeschnitten.
  * Multipart ist durch MimeKits `MaxMimeDepth` begrenzt und linear.
* **iCal:**
  * Der Aufwand wächst linear (Faltungen, EXDATE, viele Ausnahmen).
  * RRULE-Extreme laufen in Millisekunden: COUNT=2³¹−1, bis 9999, SECONDLY wird verworfen.
  * 419 Zonen × 3 Starts × 4 Regeln ohne Exception.
  * Ein Fuzzing mit 30.000 Eingaben ohne undokumentierte Exception.
  * `TZID` mit Pfaden wird abgewiesen.
* **vCard:** Ein PHOTO mit 48 Mio. Zeichen kostet linear Speicher (36 MiB Bild).
* **RTF:**
  * Die De-Kapselung übersteht 20.000 Fuzz-Eingaben.
  * Gruppentiefe und `\bin` sind begrenzt.
  * Der Writer erzeugt kein RTF, also gibt es dort nichts auszubrechen.
* **CI:**
  * Die Eingabe `minutes` des Fuzz-Workflows wird geprüft und nur per `env` übergeben.
  * `libfuzzer-dotnet` ist auf einen Commit gepinnt.
  * Der Standard für `GITHUB_TOKEN` ist `contents: read`.

## Empfohlene Reihenfolge

1. **S1, S2, S3:** Ein Prozess stürzt an einer kleinen Eingabe ab. Die Fixes sind klein und gut zu testen: eine
   Tiefengrenze, ein Cache nach Offset und keine Kapazität aus `RowCount`.
2. **S4:** Die Map vor dem ersten Schreiben gegen die B-Bäume prüfen. Das trägt das Versprechen der Änderung an Ort und
   Stelle.
3. **S5, S6:** NUL und Längen an den Stellen begrenzen, an denen der Writer binäre Strukturen baut.
4. **S7, S8, S11:** Report-Ausgabe maskieren und kürzen; Ordnertiefe begrenzen.
5. **S9, S12, S17:** `CreateNew` für Nebendateien; Source Mapping im README; Publish-Job trennen.
6. **S10, S13–S16:** Grenzen für Empfänger und Anhänge, Dokumentation, schreibgeschützte Sammlungen.

Ein Fuzzer für die Konverter (EML, iCal, vCard) und für das Ändern an Ort und Stelle würde S1 und S4 abdecken. Der
bestehende Fuzzer liest nur PST-Dateien, beginnt mit selbst geschriebenen Dateien und duldet bis zu 4 GB Speicher je
Eingabe. Damit fallen S2 und S3 nicht auf.
