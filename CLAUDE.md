# VB6-Projekte unter U:\Programmierung

Allgemeine Regeln für alle Praxisrechner (Patientendaten, Zugangsdaten, Datenbanken, Repos,
Ausrollen) stehen in der zentralen `CLAUDE.md` (linux1: `/root/neuserver/claude/CLAUDE.md`,
Kopie `V:\claude\CLAUDE.md`). Diese Datei regelt den VB6-Quelltext in allen Unterverzeichnissen;
Projektspezifisches steht in der `CLAUDE.md` des Projekts (z.B. `Dateilesen\CLAUDE.md`).

# Repositories

- `U:\Programmierung` selbst ist das Repo vb6wurzel und **öffentlich** (github libelle17/vb6wurzel):
  keine Patientendaten, Zugangsdaten oder Sicherheitsdetails, auch nicht in Kommentaren.
- Größere Unterverzeichnisse sind eigene Repos (u.a. Dateilesen – privat, pushen nach `origin`,
  nicht nach `oeffentlich`; NetzVerbind → nverb; BMP-Scanner; MOReiter – öffentlich, Praxiswerte nur
  in `MOReiter-Praxis.ini`). `git status` immer im jeweiligen Repo-Verzeichnis aufrufen; das
  übergeordnete Repo sieht die inneren nicht.
- Kompilierte `*.exe` nie committen.
- Unter Linux geschriebene Dateien stellt auf linux1 ein Hook auf `sturm:praxis` um (sonst kann
  Windows sie nicht ändern).

# VB6-Quelltext (`*.bas`, `*.frm`, `*.cls`, `*.ctl`, `*.vbp`)

- Die Dateien sind Latin-1/CP1252 mit CRLF, nicht UTF-8. Nie mit Werkzeugen bearbeiten, die die Datei als UTF-8 lesen/schreiben (Edit/Write o.ä.): das zerstört alle Umlaute der ganzen Datei. Stattdessen per Python byte-sicher: `open(...,'rb').read().decode('cp1252')`, ersetzen (jeden Suchtext genau einmal vorhanden prüfen, `\n` -> `\r\n`), `.encode('cp1252')` und zurückschreiben. Neue Textschnipsel mit Umlauten, die per Shell in Dateien geschrieben werden, sind UTF-8 – beim Einlesen die richtige Kodierung wählen. Danach `file <datei>` (muss ISO-8859/Non-ISO extended-ASCII mit CRLF bleiben) und `git diff | iconv -f latin1 -t utf8` prüfen: nur die beabsichtigten Zeilen dürfen sich ändern. Vor einem `git checkout -- <datei>` den bisherigen `git diff` sichern (der Nutzer hat oft eigene, noch nicht committete Änderungen).
- grep auf diese Dateien mit `-a` (sonst gelten sie als binär); hier ist `grep` ugrep, das bei `-c` ohne Treffer nichts statt `0` ausgibt.
- Hinter einer Zeilenfortsetzung ` _` darf kein Kommentar stehen (auch nicht `" & _ ' ...`); Kommentar als eigene Zeile vor die Anweisung setzen. Eine Anweisung darf höchstens 24 Fortsetzungen haben (25 physische Zeilen), sonst meldet VB6 „Zu viele Zeilenfortsetzungen“; lange SQL-Texte deshalb in mehreren Zuweisungen (`sql = sql & …`) aufbauen.
- Kopfkommentar über jeder Prozedur, darunter der Verwendungsnachweis `' Aufruf in: Modul.Prozedur, ...` (Modul = VB_Name; Ereignisse als „Ereignisprozedur“), Änderungen mit Datum (`' 1.12.26: ...`); Leerzeile zwischen den Prozeduren.
- Fehlerbehandlungen immer mit Abbrechen/Wiederholen/Ignorieren, damit man beim Debuggen per Resume an die fehlerhafte Zeile kommt – nie nur MsgBox oder stilles Wegfallen. Direkt nach der Fehlermarke:
  ```vb
  fehler:
   Select Case FehlerWahl("Modul.Prozedur")   ' ..\Fehlerbehandlung.bas
    Case vbRetry: Resume
    Case vbIgnore: Resume Next
   End Select ' FehlerWahl(...)
   ... bisherige Abbruchbehandlung (Err bleibt erhalten)
  ```
  `FehlerWahl(Ort, nurIDE, ohneIgnorieren, werte)`: `nurIDE` = Dialog nur in der IDE, in der exe still (Zusatzangaben in Laufzettel/Brief/Notfall-Laufzettel); `ohneIgnorieren` = nur Wiederholen/Abbrechen (Schreibzugriffe, Transaktionen); `werte` = `Array("Name", Wert, ...)` für die Meldung. In der IDE hält „Wiederholen“ in FehlerWahl an (F8 führt zur fehlerhaften Zeile). FehlerWahl steht seit 1.12.26 im gemeinsamen `..\Fehlerbehandlung.bas` (vb6wurzel); auch die `..\`-Module und die Generatoren (MachDatenbank `Print #299`, Formulargenerator `Print #309`) nutzen es. Jede .vbp, die ein Modul mit FehlerWahl-Aufrufen enthält, braucht `Module=Fehlerbehandlung; ..\Fehlerbehandlung.bas` (am 1.12.26 in 181 .vbp unter /DATA eingetragen); neue Projekte mit `..\`-Modulen ebenso. Reine Rollback-und-`Err.Raise`-Handler bleiben so.
- Lange Felder (longtext/blob, z.B. `CONVERT(FMemo USING latin1)`) im ADO-Recordset nur einmal lesen und in eine Variable übernehmen; das zweite Lesen liefert über ODBC Null.
