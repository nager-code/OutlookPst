# Proben zur Sicherheitsprüfung 2026-12

Die Proofs of Concept zu [`../security-review-2026-12.md`](../security-review-2026-12.md), geschrieben gegen Commit
`f770f2d`. Sie **belegen die Lücken**: Eine Probe ist grün, wenn das bemängelte Verhalten auftritt. Beim Beheben
wird die passende Probe umgedreht und als Test nach `tests/OutlookPst.Tests` übernommen.

Damit sie nicht mitgebaut werden, enden die Dateien auf `.cs.txt`. Sie nutzen interne Typen der Bibliothek und
Helfer aus `tests/OutlookPst.Tests/Support`. Sie lassen sich einzeln oder alle zusammen übernehmen.

1. Die Datei als `.cs` nach `tests/OutlookPst.Tests/` kopieren.
2. Bauen und die Klasse ausführen:

   ```bash
   dotnet build tests/OutlookPst.Tests -c Release
   ```

   ```bash
   dotnet run --project tests/OutlookPst.Tests -c Release --no-build -- -class "OutlookPst.Tests.<Klasse>" -showliveoutput
   ```

Proben, die den Speicher erschöpfen oder den Stack sprengen, starten dafür einen Kindprozess mit
`DOTNET_GCHeapHardLimit` bzw. einen Thread mit kleinem Stack. Der Testprozess selbst übersteht sie. Einige Proben
schreiben ihre Messwerte nur in die Ausgabe (`-showliveoutput`) und prüfen sie nicht.

| Datei | Klasse | Befunde |
|---|---|---|
| `SecProbeReader.cs.txt` | `SecProbeReader` | S2, S3; dazu die geprüften Punkte zu Ordnerzyklen und breiten Tabellen. Enthält einen kleinen NDB-Writer (`Synth`) für Unicode, ANSI und 4K |
| `SecProbeWriter.cs.txt` | `SecProbeWriter` | S4, S9 |
| `SecProbeConverters.cs.txt` | `SecProbeConverters` | S1, S5, S6, S10, S13, S16; dazu die geprüften Punkte zu TNEF, MIME, iCal, vCard und RTF. Der Kindprozess liest `SECPROBE_CHILD` und `SECPROBE_ARG` |
| `SecProbeReport.cs.txt` | `SecProbeReport` | S7, S8, S14, S15; dazu Nebenläufigkeit und `LruCache`. Messwerte nach `$SECPROBE_OUT`, die Größe von S8 über `SECPROBE_MESSAGES` und `SECPROBE_BLOCKS` |
| `SecProbeFolderCycle.cs.txt` | `SecProbeFolderCycle` | S11 |

Die Proben, die echte Dateien lesen, brauchen sie wie die normale Suite (`OUTLOOKPST_TESTDATA`). Sie arbeiten
immer auf Kopien.
