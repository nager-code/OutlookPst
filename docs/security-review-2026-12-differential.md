# Differential-Robustness-Test: fünf korrupte Dateien gegen drei Leser

Zu [`security-review-2026-12.md`](security-review-2026-12.md). Die Frage: Sind die leserseitigen Funde (S2, S3,
S11) Fehler nur von OutlookPst, oder teilen andere PST-Leser sie? Dazu dieselbe fehlerhafte Datei durch drei
unabhängige Parser schicken und messen, wer abstürzt, wer den Speicher erschöpft und wer sauber ablehnt.

Das ist ein Robustheitstest für Datei-Parser, wie Fuzzing. Die Dateien sind fehlerhafte Dokumente, keine Exploits.
Sie liegen nur lokal (Scratchpad), nicht im Repo.

## Die drei Leser

| Leser | Sprache | Herkunft |
|---|---|---|
| **OutlookPst** | C# | dieses Projekt (Läufe auf `6165a14` vor und `95725f9` nach den Fixes) |
| **XstReader** 1.0.6 | C# | unabhängig, teilt keinen Code (ohnehin schon Test-Orakel) |
| **libpst** 0.6.76 (`readpst`) | C | seit Jahren verbreitet, deskriptorbasiert |

## Die fünf Dateien

Erzeugt mit dem Synth-NDB-Builder aus `security-review-2026-12-repro/SecProbeReader.cs.txt`
(`[Fact] GenerateCorruptFiles`, Ziel über `CORRUPT_OUT`):

1. `01-named-property-bomb.pst` (308 KB) – Named-Property-Map mit 32768 Einträgen auf einen 8-KiB-Namen (S2).
2. `02-phantom-row-count.pst` (1,7 MB) – Wurzel-Hierarchietabelle, die 100 Mio. Zeilen behauptet; die Blöcke
   fehlen (S3).
3. `03-phantom-row-count-4k.ost` (2,2 MB) – dasselbe als 4K-OST, ~1,06 Mrd. Zeilen (S3).
4. `04-folder-self-cycle.pst` (271 KB) – ein Ordner, dessen Hierarchietabelle ihn selbst als Kind listet (S11).
5. `05-truncated-after-header.pst` (18 KB) – gültiger Header, Datei danach abgeschnitten (Grundlinie).

## Der Rahmen

Jeder Leser läuft über alle Daten der Datei (Ordner, Nachrichten, Texte, Empfänger, Anhänge), in einem eigenen
Prozess, gedeckelt auf **1 GiB** (verwalteter Heap für .NET per `DOTNET_GCHeapHardLimit`, 2 GB virtuell für
`readpst` per `ulimit -v`), mit **60 s** Zeitgrenze und hartem Abbruch über 3 GiB RSS. Der .NET-Harness ruft
OutlookPst und XstReader über dieselbe Schleife auf (`harness/Program.cs`), `readpst -o <tmp> -q -e`. Die Spitze ist
`VmHWM` aus `/proc`. Der Ordner-Zyklus (4) würde einen rekursiven Walker in den Stacküberlauf treiben; der Harness
bricht bei Tiefe 10.000 selbst ab, damit der Testprozess überlebt — der Abbruch zeigt also, dass der Leser dem
Zyklus folgt.

## Ergebnis vor den Fixes (6165a14)

| Datei | OutlookPst (6165a14) | XstReader 1.0.6 | libpst 0.6.76 |
|---|---|---|---|
| 01 named-property-bomb | ⚠️ **266 MiB** (870× der Datei), ok | 41 MiB, ok | 2 MiB, ok (11,5 s) |
| 02 phantom-rows (Unicode) | ⚠️ ~0,8 GB angefordert, dann `PstFormatException` | 7 MiB, leer | 2 MiB, ok |
| 03 phantom-rows (4K) | ❌ **OutOfMemory** (Prozess tot) | 9 MiB, leer | 2 MiB, ok |
| 04 folder-self-cycle | ❌ folgt dem Zyklus (Abbruch bei Tiefe 10.000) | ❌ folgt dem Zyklus | ✅ ok |
| 05 truncated | ✅ `PstFormatException` | ✅ `XstException` | ✅ „Could not get root record“ |

## Was das zeigt

* **S2 und S3 sind OutlookPst-eigen.** Bei 01 hält OutlookPst 266 MiB, wo XstReader 41 MiB und libpst 2 MiB
  brauchen. Bei 03 stirbt nur OutlookPst (OOM); die beiden anderen geben eine leere Liste bzw. „ok“ zurück. Bei 02
  fordert OutlookPst eine 0,8-GB-Liste an (das RSS-Hochwasser zeigt sie nicht, weil die Nullseiten nicht angefasst
  werden) und wirft dann die dokumentierte `PstFormatException`. Beide Male reserviert OutlookPst nach der Zahl, die
  die Datei behauptet — genau S2/S3. Die anderen Leser tun das nicht.
* **libpst ist gegen alle fünf robust.** Sein deskriptorbasierter Aufbau zählt keine Größe aus der Datei vor und
  folgt dem Ordner-Zyklus nicht (es dedupliziert über die Descriptor-IDs). Der Preis bei 01 sind 11,5 s statt
  Bruchteilen.
* **Der Ordner-Zyklus (S11) ist branchenweit.** XstReader folgt ihm genauso wie OutlookPst; ein rekursiver Walker
  liefe in beiden über. Das stützt die Empfehlung aus S11, die Ordnertiefe in `PstFolder` selbst zu begrenzen, statt
  sich auf den Aufrufer zu verlassen.
* **Die Grundlinie stimmt.** Alle drei lehnen die abgeschnittene Datei sauber ab.

## Ergebnis nach den Fixes (95725f9)

Derselbe Rahmen, dieselben fünf Dateien, nach S2, S3 und S11 (Commit `95725f9`). Nur die OutlookPst-Spalte wird neu
gemessen; XstReader 1.0.6 und libpst 0.6.76 sind unveränderte Fremdstände und werden übernommen.

| Datei | OutlookPst (95725f9) | XstReader 1.0.6 | libpst 0.6.76 |
|---|---|---|---|
| 01 named-property-bomb | ✅ **33 MiB** (vorher 266 MiB), ok (8 Einträge) | 41 MiB, ok | 2 MiB, ok (11,5 s) |
| 02 phantom-rows (Unicode) | ✅ **40 MiB**, dokumentierte `PstFormatException` (vorher ~0,8 GB angefordert) | 7 MiB, leer | 2 MiB, ok |
| 03 phantom-rows (4K) | ✅ **44 MiB**, dokumentierte `PstFormatException` (vorher OutOfMemory, Prozess tot) | 9 MiB, leer | 2 MiB, ok |
| 04 folder-self-cycle | ✅ **27 MiB**, `PstFormatException` ab Tiefe 256 (vorher dem Zyklus bis Tiefe 10.000 gefolgt) | ❌ folgt dem Zyklus | ✅ ok |
| 05 truncated | ✅ `PstFormatException` (9 MiB) | ✅ `XstException` | ✅ „Could not get root record“ |

Die genauen Meldungen nach den Fixes:

* 01: kein Wurf, 8 Named-Property-Einträge gelesen, Spitze 33 MiB.
* 02: `The file is damaged: block BID(0x…100000, data, idx=262144) holds 2199 bytes, its entry says 8176`.
* 03: `The file is damaged: block BID(0x…100000, data, idx=262144) holds 19696 bytes, its entry says 65512`.
* 04: `The file is damaged: folders are nested more than 256 deep, so a folder lists itself or one above it as a subfolder.`
* 05: `The file is damaged: it refers to 512 bytes beyond its end`.

## Was die Fixes ändern

* **S2 (01) ist behoben.** OutlookPst hält jetzt 33 MiB statt 266 MiB — unter XstReader (41 MiB) und in derselben
  Größenordnung wie die anderen; die 870-fache Verstärkung ist weg, weil die Named-Property-Map jeden Namen je
  Offset nur einmal dekodiert und teilt.
* **S3 (02, 03) ist behoben.** Keine Vorab-Reservierung mehr aus der behaupteten Zeilenzahl: Der Lauf wächst die
  Liste zeilenweise, trifft den fehlenden/zu kurzen Block, den die Tabelle nennt, und wirft die dokumentierte
  `PstFormatException` bei 40 bzw. 44 MiB. Vor allem bei 03 ist das der Sprung von einem toten Prozess (OOM) zu
  einem sauberen Fehler mit beschränktem Speicher. OutlookPst steht damit bei 01–03 in derselben Spalte wie libpst.
* **S11 (04) ist behoben.** `PstFolder` begrenzt die Tiefe selbst und wirft ab 256 `PstFormatException`, statt dem
  Zyklus zu folgen, bis der Harness bei Tiefe 10.000 abbricht. OutlookPst beendet den Zyklus jetzt aus eigener Kraft
  — anders als XstReader, das ihm weiter folgt — und verlangt dem Aufrufer keine eigene Tiefengrenze mehr ab.
* **Die Grundlinie (05) bleibt.** Die abgeschnittene Datei wird weiter sauber mit `PstFormatException` abgelehnt.

## Ergebnis nach dem Merge mit main (7f90ba6)

main hat dieselben Befunde parallel behoben; nach dem Zusammenführen (Commit `7f90ba6`) noch einmal derselbe Rahmen,
nur die OutlookPst-Spalte:

| Datei | OutlookPst (7f90ba6) | Änderung gegenüber 95725f9 |
|---|---|---|
| 01 named-property-bomb | ✅ 35 MiB, ok (8 Einträge) | gleich |
| 02 phantom-rows (Unicode) | ✅ 35 MiB, `PstValueTooLargeException` (400.002.624 Byte Zeilen) | früher erkannt: die Zeilen einer Tabelle zählen jetzt gegen die Grenze für Werte, bevor ein Block gelesen wird |
| 03 phantom-rows (4K) | ✅ 37 MiB, `PstValueTooLargeException` (4.258.280.000 Byte Zeilen) | ebenso |
| 04 folder-self-cycle | ✅ 28 MiB, ok (6 Einträge) | der Ordner, der sich selbst listet, wird ausgelassen; die Datei wird ganz gelesen statt mit einem Fehler abzubrechen |
| 05 truncated | ✅ `PstFormatException` (7 MiB) | gleich |

Beide Ausnahmen sind dokumentiert (`PstValueTooLargeException` ist wie `PstFormatException` eine `IOException` und
nennt die Länge des Werts); keine Datei braucht mehr als 37 MiB. Zusätzlich liest der gemergte Stand alle 41 Dateien des
Testkorpus `pst-test-corpus` so, wie dessen Manifest es erwartet; der Stand `95725f9` verfehlte drei davon
(`deep-folders.pst` wegen der Tiefengrenze, `name-map-names-overlap.pst` und `apptime-out-of-range.pst`).

## Nachstellen nach den Fixes

Wie oben, aber mit einem auf OutlookPst beschränkten Harness (die XstReader- und libpst-Spalten ändern sich nicht
und werden übernommen):

```bash
# 1. Dateien erzeugen:
cp docs/security-review-2026-12-repro/SecProbeReader.cs.txt tests/OutlookPst.Tests/SecProbeReader.cs
CORRUPT_OUT=<dir> dotnet run --project tests/OutlookPst.Tests -c Release -- -method "*GenerateCorruptFiles*" -showliveoutput
rm tests/OutlookPst.Tests/SecProbeReader.cs   # Probe bleibt .cs.txt, nicht im Build
```

```bash
# 2. OutlookPst-Harness bauen (ProjectReference auf src/OutlookPst) und je Datei gedeckelt laufen lassen:
for f in <dir>/0*.pst <dir>/0*.ost; do bash docs/security-review-2026-12-repro/diff-run.sh outlookpst "$f"; done
```

## Nachstellen (voller Differential-Test, alle drei Leser)

```bash
# 1. Dateien erzeugen (Generator liegt im Repro-Ordner als .cs.txt):
cp docs/security-review-2026-12-repro/SecProbeReader.cs.txt tests/OutlookPst.Tests/SecProbeReader.cs
CORRUPT_OUT=<dir> dotnet run --project tests/OutlookPst.Tests -c Release -- -method "*GenerateCorruptFiles*" -showliveoutput
```

```bash
# 2. Harness bauen (verweist auf OutlookPst.dll und XstReader.Api.dll aus den Build-Ausgaben) und je Leser/Datei
#    gedeckelt laufen lassen; das Skript steht in security-review-2026-12-repro/.
```

`readpst` kommt aus `pst-utils` (`apt-get install pst-utils`). Der Harness und das Runner-Skript sind in
[`security-review-2026-12-repro/`](security-review-2026-12-repro/) als `DiffHarness.cs.txt` und `diff-run.sh`
abgelegt.
