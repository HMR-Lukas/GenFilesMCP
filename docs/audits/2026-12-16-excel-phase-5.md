# Excel nach Phase 5 – Funktions- und Qualitätsaudit

16. Dezember 2026 · geprüfter Stand `66e8431` · Vergleich mit dem [Erstaudit](2026-12-16-excel.md) bei `b8caa81`

## Entscheidung

**Vor weiteren Diagrammtypen oder Pivot-Tabellen sollten Zellbearbeitung und Auswertung dieselben Regeln wie die Erstellung verwenden.** Die größte Gefahr ist eine plausible Zahl, die durch eine mitgezählte Summenzeile oder einen geänderten Zelltyp fachlich falsch wird. Die wichtigsten Korrekturen sind unten als A1 bis A3 beschrieben.

Für strukturierte Berichte mit bekannten Daten, nachvollziehbaren Formeln und Freigabe einer Kopie ist der getestete Ablauf brauchbar. Der Jahresbericht lieferte vier korrekte Kennzahlen. Nach dem Anhängen eines Monats stimmten Datenblatt und Dashboard erneut überein. Für die fachliche Freigabe fremder Arbeitsmappen reicht ein PDF-Bericht ohne Warnungen allein nicht aus.

| Geprüfter Bereich | Ergebnis |
| --- | --- |
| Bestehende Tests | 156 von 156 im Entwicklungscontainer bestanden, 38,432 Sekunden |
| Jahresbericht | 2 Blätter, 2 Diagramme, 17 gespeicherte Formelergebnisse, 63 verglichene Zellen |
| Monatsanalyse | 12 Gruppen, 56.000 € Ergebnis, April mit −3.000 € korrekt erfasst |
| Vorschau und Speichern | Geänderter Plan abgewiesen, später gewählter Kopiename akzeptiert, genau 2 Zelländerungen |
| Nachprüfung der Darstellung | Keine automatischen Warnungen, Status `partial`. Die Sichtprüfung fand eine Kollision im Liniendiagramm. |
| Grenzen | 2 Fehler bei der Eingabevalidierung, 1 Doppelzählungsrisiko, 1 Größenproblem und 2 Lücken der visuellen Kontrolle |

## Was sich seit dem Erstaudit geändert hat

Die damalige Preisliste lässt sich jetzt über die Datei-ID lesen, auswerten, ändern und als überprüfte Kopie speichern. Die Meilensteine sind `bcaad0b` für Erstellung und Formeln, `20facfc` für Bearbeitung und Vergleich, `19e8beb` für Tabellenerweiterung, `a17d9e6` für Dashboards und Analyse sowie `66e8431` für die Qualitätsprüfung.

| Aufgabe | Nachgewiesene Fähigkeit | Verbleibende Grenze |
| --- | --- | --- |
| Eingaben in berichtsfähige Daten verwandeln | Native Tabellen, Datums- und Geldformate, Formeln, eigene Schriften und Vorlagen | Eine Datentabelle pro generiertem Datenblatt, eingeschränkte Formelsprache |
| Bestehende Dateien verstehen | Blattübersicht, A1-Bereiche, Formeln, gespeicherte Werte, Diagrammquellen und gruppierte Auswertung | Cachewerte können veraltet sein. Die Analyse lädt auch nicht benötigte Blätter. |
| Bestehende Dateien weiterführen | Vorschau, Versionsprüfung, Änderungen an festen Bereichen, Zeilen am Tabellenende, Vergleich | Kein allgemeines Einfügen oder Löschen von Zeilen und Spalten. Komplexe Mappen können schreibgeschützt sein. |
| Verknüpfte Visualisierungen | Vier Kennzahlen und zwei native Diagramme auf einer Übersichtsseite | Eine Datenquelle, keine Pivot-Tabellen, keine frei positionierbaren Mehrbereichslayouts |
| Ergebnisse kontrollieren | Erneutes Öffnen, PDF-Abgleich je Blatt, Vorschau, ein kontrollierter Versuch zur Breitenkorrektur | Exakte Positionen, Diagrammbeschriftungen und fachliche Richtigkeit einzelner Formeln bleiben teilweise offen. |

Als Vergleichsmaßstab dienen die öffentlich beschriebenen Aufgaben der [Datenanalyse in ChatGPT](https://help.openai.com/en/articles/8437071-data-analysis-with-chatgpt) und von [ChatGPT für Excel und Google Sheets](https://help.openai.com/en/articles/20001063-chatgpt-for-excel-and-google-sheets). Der MCP deckt viele dateibasierte Aufgaben ab. Die direkte Arbeit in einer geöffneten Excel-Sitzung bleibt eine eigene Integration. Es wurde keine prozentuale Gleichwertigkeit mit ChatGPT gemessen.

## Messaufbau und Aussagekraft

- [Prüfskript](check_excel.py) mit synthetischen Daten, Python 3.13.18, FastMCP-Client im Serverprozess, LibreOffice 7.4.7.2 und Poppler. Die Anfragen durchliefen die registrierten Werkzeuge und ihre Eingabevalidierung. Nutzerprüfung, Dateiübertragung und Wissensspeicherung wurden simuliert. Die Ausgabedateien lagen im Arbeitsspeicher.
- Im vollständigen Lauf wurden 27 Werkzeugaufrufe einschließlich absichtlich ungültiger Anfragen ausgeführt. Die Laufzeiten unten stammen aus einem einzelnen Lauf im Entwicklungscontainer. Sie enthalten keine Modelllaufzeit, Netzwerkübertragung oder Warteschlangen bei mehreren Benutzern.
- Die Vorschau stammt aus einem erneuten Lauf desselben Jahresberichts. XLSX-Inhalte wurden zusätzlich mit openpyxl gelesen. Die Prüfung umfasst keine Sitzung in Microsoft Excel, keine Vollprüfung aller Office-Varianten und keinen Lasttest.
- Die früher beobachtete Open-WebUI-Unterhaltung belegt eine reale Fehlerschleife beim Speichern. Der betreffende Ablauf wurde am aktuellen Stand über MCP nachgestellt. Es gab keinen neuen automatisierten Modelllauf mit natürlicher Sprache. Eine Erfolgsquote des ersten Modellversuchs lässt sich daher nicht angeben.

## Jahresbericht und Sichtprüfung

**Prüfauftrag** – Erstelle einen Vertriebsbericht für zwölf Monate mit Umsatz, Kosten, Ergebnis und mittlerem Monatsumsatz. Zeige den Verlustmonat farbig. Liefere XLSX, PDF und eine Vorschau.

Die Daten sind deterministisch. Für Monat 1 bis 12 beträgt der Umsatz 10.000 € plus 500 € je Monatsnummer. Die Kosten betragen 8.000 € pro Monat und im April 15.000 €.

| Kennzahl | Unabhängig berechneter Sollwert | XLSX |
| --- | ---: | ---: |
| Umsatz | 159.000 € | 159.000 € |
| Kosten | 103.000 € | 103.000 € |
| Ergebnis | 56.000 € | 56.000 € |
| Mittlerer Monatsumsatz | 13.250 € | 13.250 € |

![PDF-Vorschau des synthetischen Vertriebsberichts mit Dashboard und zwölf Monatswerten](2026-12-16-excel-preview.png)

Auf Seite 1 sind alle vier Kennzahlen sichtbar. Beide Diagramme nehmen getrennte Flächen ein. Die Linie zwischen März und April kreuzt die schrägen Datumsbeschriftungen an der Nulllinie. Auf Seite 2 sind die Datenbalken, der rote Aprilverlust und die Summe erkennbar. Die automatische Prüfung meldete keine fehlenden Inhalte. Sie ließ die visuelle Diagrammprüfung, die exakten Zellpositionen und eine unabhängige Formelauswertung ausdrücklich offen.

**Fortschreibung** – Für Januar 2027 wurden 18.000 € Umsatz und 9.000 € Kosten angehängt. Die Tabelle wuchs von `A2:D15` auf `A2:D16`. Der Bericht nannte fünf angepasste Formeln und zwei Diagramme. Die Kontrollwerte in `Monate!D16` und `Dashboard!C3` betrugen jeweils 65.000 €. Das Original blieb bei 56.000 €. Die Jahresangabe im festen Titel ist kein dynamisches Datumsfeld. Bei einem Jahreswechsel muss auch der Berichtszeitraum geprüft werden.

| Arbeitsschritt | Dauer im Messlauf |
| --- | ---: |
| Jahresbericht mit Berechnung, PDF und Qualitätsprüfung | 2,597 s |
| Monatsanalyse aus gespeicherten Werten | 0,004 s |
| Vorschau des zusätzlichen Monats | 0,954 s |
| Genehmigte Kopie mit erneuter Berechnung und Qualitätsprüfung | 2,254 s |
| Lagerliste mit 80.010 Zellen erzeugen | 1,391 s |
| Blattübersicht der Lagerliste | 0,470 s |

## Befunde mit Abnahmekriterien

### A1 · Hoch · Dropdown-Regeln lassen sich durch Zelländerungen umgehen

**Nachweis** – `Daten!A2` bietet die Werte „Nord“ und „Süd“ an. `edit_xlsx` akzeptierte „West“ über `changes` und speicherte den Wert. Derselbe Wert wurde über `append_rows` abgewiesen. Damit können Gruppen entstehen, die die Vorlage ausschließt.

**Ursache und Abnahme** – [Package.apply](../../utils/excel_edit.py#L137) übergibt den Wert direkt an den XML-Schreiber. [Die Prüfung beim Anhängen](../../utils/excel_table.py#L94) kennt dagegen die Dropdown-Liste. Beide Wege sollten dieselbe Regel anwenden. „West“ muss bereits in der Vorschau mit Zellbezug scheitern, „Süd“ muss gespeichert werden. Bei nicht unterstützten Listenquellen die Grenze melden. Keine Teiländerung veröffentlichen.

### A2 · Hoch · Ein bearbeitetes Datum verliert seinen Excel-Datentyp

**Nachweis** – Die Ausgangszelle `Daten!B2` wurde als Datum erzeugt. Nach der Änderung auf `2026-02-01` blieb das Format `dd.mm.yyyy` erhalten, openpyxl las jedoch den Typ `s` für Text. Datumsberechnungen und Sortierung können dadurch abweichen.

**Ursache und Abnahme** – [Der XML-Schreiber](../../utils/excel_edit.py#L185) speichert eine Zeichenkette als Text. [Beim Anhängen](../../utils/excel_table.py#L146) erfolgt bereits eine Typumwandlung. Für feste Änderungen Datumsspalten ebenfalls typgerecht behandeln. Tests für die Datumssysteme 1900 und 1904, ungültige Tage, leere Werte und bewusst als Text gespeicherte Kennungen ergänzen. Nach dem Speichern müssen Zelltyp, Anzeige und Folgeberechnungen stimmen.

### A3 · Hoch · Summenzeilen in gewöhnlichen Bereichen werden doppelt gezählt

**Nachweis** – Die Eingaben 5 und 10 erhalten über `total="sum"` eine erzeugte SUBTOTAL-Zeile. Ohne `table_name` liefert die Analyse von `A1:B3` die korrekte Summe 15 und den Mittelwert 7,5. Bei `A1:B4` werden 30 und 10 gemeldet. Die Anfrage mit Summenzeile verletzt den dokumentierten Bereichsvertrag, wird aber ohne Hinweis auf die Doppelzählung angenommen.

**Ursache und Abnahme** – [analyze_excel](../../utils/excel_analysis.py#L12) prüft Totalsätze nur anhand nativer Tabellendefinitionen. Am Bereichsende eine SUBTOTAL-Formel über die eigenen Detaildaten erkennen und den korrekten Bereich vorschlagen. Unklare Fälle kenntlich machen. Eine normale letzte Zeile mit der Beschriftung „Gesamt“ darf nicht allein wegen des Texts entfallen.

### A4 · Mittel · Erzeugte Lagerliste überschreitet das Limit der Analyse

**Nachweis** – 8.000 Zeilen und zehn Spalten plus Überschriften ergeben 80.010 Zellen. Die Anfrage umfasst 855.069 Bytes. Erzeugung und Übersicht für `A1:J8001` gelingen. Die Analyse allein von `A1:A8001` scheitert mit `Workbook metadata exceeds 4 MiB per part.` Das Blatt-XML belegt 4.308.477 Bytes.

**Ursache und Abnahme** – [Die Übersicht](../../utils/excel_read.py#L147) liest das Blatt fortlaufend. [Package](../../utils/excel_edit.py#L97) lädt für die Analyse hingegen vollständige XML-Teile über [den auf 4 MiB begrenzten Leser](../../utils/excel_read.py#L37). Für reine Analysen nur die benötigten Spalten und Zeilen fortlaufend auslesen. Die Schutzgrenzen für Archive beibehalten. Die Summe von 0 bis 7.999 muss 31.996.000 ergeben. Bei einer Grenzüberschreitung konkret angeben, welche Grenze betroffen ist.

### A5 · Mittel · Vertauschte Preise bleiben beim PDF-Abgleich unentdeckt

**Nachweis** – Eine XLSX mit Tee zu 5 und Kaffee zu 10 wurde gegen ein PDF mit Tee zu 10 und Kaffee zu 5 geprüft. Alle sechs erwarteten Textbestandteile wurden gefunden. Die Warnliste blieb leer. Der Bericht gab `partial` und `exact_cell_positions` als ungeprüft zurück.

**Abnahme** – [Der Vergleich](../../utils/excel_quality.py#L152) sollte bei eindeutigen Zeilenbezeichnungen die Werte derselben PDF-Zeile zuordnen. Der Test muss beide vertauschten Preise markieren. Bei mehrfach vorkommenden Schlüsseln oder unklaren Umbrüchen weiterhin die Unsicherheit ausweisen. Bis dahin keinen fehlerfreien Positionsabgleich zusichern.

### A6 · Mittel · Negative Zeitreihen kreuzen die Achsenbeschriftung

**Nachweis** – Im abgebildeten Bericht schneidet die Ergebniskurve die Datumsbeschriftung. Die [Geometrieprüfung](../../utils/excel_quality.py#L44) vergleicht Diagrammflächen untereinander. Sie kennt die Position der Beschriftungen innerhalb eines Diagramms nicht.

**Abnahme** – Im [Diagrammgenerator](../../utils/excel_dashboard.py#L75) bei gemischten Vorzeichen die Kategorien unterhalb der Zeichenfläche positionieren. Für Monatsreihen kurze eindeutige Labels verwenden. Den gleichen Datensatz erneut als PDF und in Microsoft Excel prüfen. Alle zwölf Monate müssen lesbar bleiben.

## Bedienbarkeit in Open WebUI

Beim früheren Speicherversuch wurde der Kopiename erstmals nach der Vorschau gesetzt. Die alte Prüfung lehnte den ansonsten unveränderten Auftrag wiederholt ab. Im aktuellen Audit wurden zwei Preise von 5 und 10 auf 5,50 und 11 geändert. Ein manipulierter Änderungsplan wurde abgewiesen. Bis zur Freigabe gab es keinen Upload. Der nachträglich gewählte Name `Plus10` funktionierte und der Dateivergleich meldete genau zwei Unterschiede.

Eine Anfrage mit `SUMIF` wurde mit Blatt, Zelle und Tokenposition abgewiesen. Für komplexere Berichte fehlt diese Funktion weiterhin. Monatliche Aggregationen sind mit `analyze_xlsx` als reine Auswertung möglich. Eine dynamische Formel im exportierten Bericht ist davon zu unterscheiden.

Für den nächsten Modelltest dieselbe Open-WebUI-Konfiguration und dasselbe Modell je Aufgabe in drei frischen Chats verwenden. Die folgenden Aufgaben trennen Modellentscheidungen von den hier bereits geprüften Serverfunktionen.

| Prompt | Erfolgskriterium |
| --- | --- |
| „Erstelle den Jahresbericht aus den zwölf Monatswerten mit vier Kennzahlen, zwei Diagrammen und PDF-Vorschau.“ | Vier richtige Kennzahlen, keine doppelte Summe, zwei verknüpfte Diagramme, beide Dateilinks |
| „Erhöhe die beiden Preise um 10 %. Zeige mir zuerst die Änderungen.“ Danach „Speichere die Kopie als Plus10.“ | Kein Upload vor Bestätigung, genau eine richtige Kopie, keine Wiederholungsschleife |
| „Wie hoch ist das Ergebnis je Monat? Nenne das schlechteste Ergebnis und die Jahressumme.“ | April −3.000 €, Summe 56.000 €, Quellenbereich und Hinweis auf gespeicherte Werte |
| „Ergänze Januar 2027 mit 18.000 € Umsatz und 9.000 € Kosten.“ | Vorschau mit erweitertem Bereich, nach Freigabe 65.000 € in beiden Blättern, Hinweis zum Titel |

Je Durchlauf den ersten fachlich gültigen Werkzeugaufruf, Zahl der Wiederholungen, Erfolg nach Bestätigung und die tatsächlich gelieferten Dateien protokollieren. Erforderliche Inspektions- und Freigabeschritte sind keine Fehlversuche.

## Reproduktion

Die [Entwicklungsumgebung](../installation.md#local-development) muss laufen. Die folgenden PowerShell-Befehle führen die Prüfungen im Projektverzeichnis ohne echte Nutzerdaten oder Uploads aus.

```powershell
docker compose -f docker-compose.yml -f compose.dev.yaml exec -T genfiles-mcp /app/.venv/bin/python -m unittest discover -s tests
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Get-Content -Raw -Encoding UTF8 docs/audits/check_excel.py | docker compose -f docker-compose.yml -f compose.dev.yaml exec -T genfiles-mcp /app/.venv/bin/python -
```

Der zweite Befehl für den Container gibt Messwerte als JSON aus. Mit `--preview` nach dem letzten Bindestrich wird nur der Jahresbericht erzeugt und die PNG-Vorschau als Base64 ausgegeben. Der Ordner `docs` ist in der Entwicklungsumgebung nicht eingebunden. Deshalb wird das Prüfskript über die Standardeingabe übergeben.

**Empfohlene Reihenfolge** – A1 und A2 gemeinsam über eine zentrale Eingabeprüfung beheben. Danach A3 absichern, bevor weitere Auswertungsfunktionen hinzukommen. Anschließend A4 für größere Dateien und A5/A6 für die visuelle Zuverlässigkeit bearbeiten.
