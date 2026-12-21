# PowerPoint im GenFilesMCP

## Schnellstart für Open WebUI

> Erstelle aus fiktiven Verkaufszahlen für eine Kaffeerösterei einen Bericht mit sechs Folien im Design „report“. Stelle auf einer Folie die Kernaussage links und ein editierbares Liniendiagramm rechts dar. Zeige die Umsatzanteile als Ringdiagramm. Ergänze eine Preistabelle mit rechtsbündigen Eurobeträgen, eine Fußzeile „Beispieldaten“ und Foliennummern. Liefere PowerPoint und PDF, prüfe das Layout und nenne verbleibende Warnungen.

Die [Beispielanfrage](../example/powerpoint/report.json) lässt sich direkt als `body` von `generate_powerpoint` verwenden. Sie benötigt keine externen Bilder. `output_format: "both"` liefert PPTX und PDF. Die PDF-Prüfung mit `quality_check: true` vergleicht auch die Texte einzelner Tabellenzellen und sichtbare Kategorien von Diagrammen. Die grafisch dargestellten Werte prüft sie nicht.

Ohne Vorlage wählt `layout.preset` das Design. Der Standard ist `report`, für ältere Präsentationen gibt es `classic`. Mit `layout.footer` und `layout.slide_numbers` erhalten Inhaltsfolien eine Fußzeile und eine dynamische Foliennummer.

Kombiniere `text` für Fließtext oder `bullets` für Stichpunkte mit einem einzelnen `image`, `chart` oder einer `table`. Das Feld `visual_side` auf der Folie legt die Seite des Bildes, des Diagramms oder der Tabelle fest. Mit `left` oder `right` legst du die Platzierung fest. Lässt du das Feld weg, kann der Generator die Seite wechseln.

## Design und Marke

| `layout.preset` | Gestaltung |
|---|---|
| `corporate` | Marineblau und Weiß, klare Überschriften und breite Linie |
| `luxury` | Warme Elfenbeintöne, feine Linien, Serifentitel und gerahmte Bilder |
| `minimal` | Weiß, Schiefergrau und großzügige Absatzabstände |
| `technology` | Indigoblau, kühle Hintergründe und vertikaler Akzent |
| `dark` | Dunkle Folien mit hellen Texten, türkisfarbenen Akzenten und gedämpften Tabellenlinien |
| `editorial` | Caladea, Terrakotta und cremefarbenes Papier |
| `industrial` | Kompakte Abstände, Orange, Stahlgrau und gerahmte Bilder |
| `healthcare` | Petrol und helle Blautöne |
| `sustainability` | Waldgrün, Naturtöne und Serifentitel |
| `creative` | Violett und Koralle mit kräftigem Akzent |
| `academic` | Liberation Serif, Bordeaux und feine Linien |
| `sales` | Rot und Marineblau, kompakte Abstände |

> Erstelle eine Präsentation über die Entwicklung unseres Kaffeeabsatzes im Design dark. Verwende Beispieldaten, ein Ringdiagramm, ein Säulendiagramm und eine Preistabelle. Liefere PPTX und PDF mit Qualitätsprüfung.

Eine [gemeinsame Marke](design-library.md#office-brand-profiles) ergänzt das Design. Verwende beispielsweise `{"preset":"luxury","brand_name":"Coffee.brand.json"}` als `layout`. Die Namen stehen in `list_design_assets` unter `powerpoint_presets` und `brands`. Direkte Angaben zu `heading_font`, `font_name`, `text_color`, `accent_color`, `chart_colors` und `logo` haben Vorrang vor den entsprechenden Markenwerten. Farben im PowerPoint-Aufruf bestehen aus sechs Hexadezimalstellen ohne #. Die Palette umfasst bis zu acht Farben. Eine eigene Diagrammpalette hat Vorrang vor der Akzentfarbe.

Für neue Präsentationen schreibt der Generator die Schriftpaare und die ersten sechs Diagrammfarben ins PowerPoint-Design. Bei einer PPTX- oder POTX-Vorlage bleibt der Master erhalten. Ein Preset entfällt dann. Angegebene Markenwerte oder direkte Einstellungen gelten für die erzeugten Elemente. Für ein unverändertes Vorlagendesign genügt die Vorlage allein.

## Automatische Layoutauswahl

[Beispiel mit acht Folien](../example/powerpoint/adaptive.json) für `generate_powerpoint`. Ohne Vorlage ist `layout.adaptive` standardmäßig aktiv. Für die meisten Anfragen genügt der Inhalt. Der Generator berücksichtigt Bildformat, Wortlängen, verfügbare Fläche und die vorangegangene Folie. Die Auswahl erfolgt lokal mit festen Regeln und benötigt keinen zusätzlichen KI-Dienst.

> Erstelle eine Präsentation mit fiktiven Quartalszahlen für eine Rösterei. Zeige drei Kennzahlen neben einem editierbaren Säulendiagramm auf einer Folie. Hebe auf der nächsten Folie eine einzelne Kennzahl hervor. Vergleiche zwei Vertriebswege. Schließe mit drei Handlungsempfehlungen. Wähle die Layouts automatisch und liefere PPTX und PDF mit Qualitätsprüfung.

Bei Bedarf lässt sich eine passende Variante über `slides[].composition` auswählen. Die folgenden 35 Varianten verwenden native PowerPoint-Objekte.

| Inhalt | Varianten |
|---|---|
| Titel, optional Untertitel | `hero`, `centered`, zusätzlich `divider` bei `kind: "section"` |
| Fließtext | `prose`, `statement` bis 150 Zeichen, `editorial` bis 400 Zeichen und 72 Titelzeichen, `columns` für mehrere Absätze |
| Stichpunkte | `list`, ab vier Punkten auch `list_columns` |
| Einzelbild | `image`, `panorama` |
| Bild mit Text oder Liste | `split`, `product` |
| Galerie | `gallery`, bei drei Bildern ohne feste Spaltenzahl auch `feature`, `image_strip` |
| Daten | `chart`, `table`, mit Begleittext oder Liste `data_story`, mit kurzem Diagrammtext bis 90 Zeichen ohne feste Seite auch `data_band` |
| Agenda | `agenda`, `index` |
| Zusammenfassung | `summary`, `brief`, bei drei Einträgen auch `bento` |
| Kennzahlen | `kpi`, bei einem Wert auch `big_number`, mit zusätzlichem `chart` automatisch `dashboard` |
| Ablauf | `timeline` oder `process` passend zu `kind`, alternativ `steps` für beide |
| Weitere strukturierte Folien | `roadmap`, `swot`, `comparison` und für Vergleiche auch `before_after` |

Lange Absätze, Listen und umfangreiche Abläufe können mehrere Folien ergeben. Die Notizen bleiben auf der ersten Folie. Tabellen wiederholen Kopfzeile und Einleitung. Insgesamt sind höchstens 100 Folien möglich. Eine einzelne Bearbeitung mit `add` erzeugt weiterhin genau eine Folie. Bei dichtem Inhalt empfiehlt sich die PDF-Prüfung, da Schriftmetriken beim Öffnen abweichen können.

Mit `layout.adaptive: false` bleibt die bisherige Platzierung aktiv. PPTX- und POTX-Vorlagen verwenden immer ihren eigenen Master und `layout_name`. Beide Betriebsarten unterstützen keine explizite Komposition und kein kombiniertes KPI-Diagramm.

## Phase 0 – Bewertung vom 17.12.2026

Ausgangspunkt ist Commit `6976d41`. Einfache Präsentationen sind nutzbar. Für eine bebilderte Projektpräsentation oder die Aktualisierung eines Kundenberichts fehlen wesentliche Funktionen.

| Aufgabe | Ausgangslage | Auswirkung |
|---|---|---|
| Erstellen | `Slide` akzeptiert ausschließlich Titel und Stichpunkte. Der Generator verwendet zwei Standardlayouts. | Auch gültige Bilder scheitern schon an der Eingabevalidierung. |
| Gestalten | Word hat Layouts und Bildquellen, Excel strukturierte Daten und Diagramme. PowerPoint fehlen entsprechende Optionen. | Daten und Bilder müssen von Hand ergänzt werden. |
| Überarbeiten | Kein Werkzeug liest oder ändert einzelne Folien. | Bei einer Neuerstellung gehen individuelle Gestaltung und bestehende Inhalte verloren. |
| Ausliefern | Editierbare PPTX, PDF, Vorschau und Vergleich von Seitenzahl, Text und Schriften sind vorhanden. | Eine passende Seitenzahl garantiert keine lesbaren Folien. |

[ChatGPT für PowerPoint](https://help.openai.com/en/articles/20001242-chatgpt-for-powerpoint) dient als funktionaler Maßstab für Erstellung, Analyse und gezielte Überarbeitung. Hier arbeitet das Modell mit Dateien über MCP. Die direkte Bedienung der geöffneten Präsentation in einer PowerPoint-Seitenleiste liegt außerhalb dieses Vergleichs.

## Phasen und Abnahme

Jede Phase endet nach Prüfung mit einem eigenen Commit. Bestehende Anfragen mit Titel und Stichpunkten bleiben gültig.

1. **Bilder** – Upload-ID und öffentliche HTTPS-Adresse, unverzerrte Einbettung, Bildunterschrift, verständliche Fehler ohne Teilausgabe.
2. **Gestaltung** – Einheitliche Typografie und Farben, Titelfolie, Inhaltsfolie, Bild mit Text und Referentennotizen. Beispiel als PDF kontrollieren.
3. **Daten** – Native Tabellen und Diagramme erzeugen und nach erneutem Öffnen auf Werte und Bearbeitbarkeit prüfen.
4. **Bestandsdateien** – Folien und Objekte mit IDs auslesen, Text gezielt in einer Kopie ändern, unveränderte Folien und Master prüfen.
5. **Qualität** – Risiken für Überlauf und Überschneidungen lokalisieren, Grenzfälle und Gesamtintegration testen.
6. **Design und Vorlagen** – PPTX und POTX aus dem Chat, der Bibliothek oder von öffentlichen HTTPS-Adressen verwenden. Folienmaster, Seitenformat und Layouts beibehalten.
7. **Folientypen und Vorlagenprüfung** – Neue Folien aus bearbeitbaren Formen aufbauen und die gespeicherte Präsentation mit der Vorlage vergleichen.
8. **Bildgestaltung** – Galerien, Bildplatzhalter, Zuschnitt und Folienhintergründe mit Prüfung der Bildproportionen.
9. **Präsentationen überarbeiten** – Änderungen an Folien und Objekten als Vorschau prüfen und nach Versionsabgleich in einer Kopie anwenden.
10. **Layout korrigieren** – Textpositionen in der PDF prüfen und Korrekturen anhand eines zweiten Exports bewerten.

## Phase 12 – Dramaturgie und Referentennotizen

[Beispiel für eine achtminütige Entscheidungsvorlage](../example/powerpoint/story.json)

> Plane mit plan_powerpoint_story eine achtminütige Entscheidungsvorlage für die Geschäftsführung einer Rösterei. Ziel ist die Freigabe von 800 € für einen vierwöchigen Test mit einem zweiten Versandtag. Erstelle sieben Folien mit klaren Aussagen, einem editierbaren Diagramm und einem Vergleich der Optionen. Nutze ausdrücklich fiktive Beispieldaten. Schreibe natürliche Referentennotizen mit Übergängen. Prüfe Redezeit und Layout und liefere PPTX und PDF.

### Vom Vortrag zum Foliensatz

1. `plan_powerpoint_story` erstellt lokal eine Gliederung mit Leitfragen, Inhaltsvorschlägen und Zeitfenstern. Der Aufruf erzeugt keine Datei. `slide_count` zählt 2 bis 100 Vortragsfolien einschließlich Einstieg und Schluss. Eine zusätzliche Agenda und Abschnittstrenner können bei der Erstellung ergänzt werden.
2. Das Modell formuliert die Aussagen anhand der bereitgestellten Fakten. Es übergibt das zurückgegebene `story`-Objekt zusammen mit den fertigen `slides` an `generate_powerpoint`. Auch ohne vorherigen Plan lässt sich `story` direkt angeben.
3. Der Generator behält die Eingabereihenfolge bei. Er verteilt die Redezeit nach der Aufteilung langer Inhalte neu. Folien mit Bildquellen am Ende sind vom Zeitbudget ausgenommen. Es gibt keinen automatischen Folienwechsel.

```json
{
  "slide_count": 7,
  "story": {
    "arc": "decision",
    "audience": "Geschäftsführung der Rösterei",
    "goal": "Freigabe für einen vierwöchigen Versandtest",
    "duration_minutes": 8,
    "language": "de"
  }
}
```

| Ablauf | Leitgedanke |
|---|---|
| `decision` | Problem belegen, Alternativen und Risiken abwägen, konkrete Entscheidung erbitten |
| `pitch` | Bedarf zeigen, Lösung erklären, Nutzen belegen und um eine Zusage bitten |
| `briefing` | Ausgangslage, Entwicklung, Auswirkungen und nächste Schritte erläutern |
| `training` | Prinzip erklären, Beispiel zeigen, üben und das Gelernte zusammenfassen |

`audience` und `goal` sind erforderlich. Standardwerte sind `briefing`, zehn Minuten und deutsche Hinweise. `language: "en"` wählt englische Hinweise. Die Spracheinstellung übersetzt keine Folieninhalte. Der Server sendet das Briefing an keinen zusätzlichen KI-Dienst.

### Titel, Gestaltung und Zeitplan

- `title` bleibt erforderlich. Ein optionales `takeaway` ersetzt den sichtbaren Titel durch eine Kernaussage. Bei einem allgemeinen Titel wie „Umsatz“ kann der Generator stattdessen die erste und letzte Kategorie einer einzelnen Diagrammreihe mit Werten nennen oder eine einzelne Kennzahl anzeigen. Für exakt vorgegebene Titel den Story-Modus weglassen.
- `story_role` übernimmt bei Bedarf die Rolle aus dem Plan, etwa `evidence` oder `decision`. Im adaptiven Modus berücksichtigt die Layoutauswahl die Rolle und die letzten drei Layouts. Vorlagen, Canvas-Folien und explizite Layoutvorgaben haben Vorrang. Agenda und Abschnittstrenner erhalten ihre Rolle automatisch.
- Eigene `notes` haben Vorrang. Fehlende Notizen ergänzt der Server mit Sprechhinweisen aus Leitfrage, Zeitbudget, Folieninhalt und Übergang. Diese können Zielgruppe und Ziel enthalten und sind für Empfänger der PPTX lesbar. Mit `story.speaker_notes: false` entfallen die automatisch ergänzten Hinweise. Bildquellen bleiben erhalten.
- Mit `quality_check: true` zeigt `quality.story.slides` für jede Vortragsfolie die Eingabeposition, Rolle, Startzeit, Redezeit, Herkunft der Notizen und das Layout. `quality.story.warnings` meldet allgemeine, lange oder doppelte Titel, drei gleiche Layouts hintereinander, weniger als zehn Sekunden pro Folie oder Notizen mit mehr als 150 Wörtern pro Minute. Diese Hinweise ersetzen keine inhaltliche Prüfung.

## Phase 13 – Freie Foliengestaltung

[Beispiel mit Prozess und Vertriebszahlen](../example/powerpoint/canvas.json)

> Erstelle eine Präsentation mit zwei frei gestalteten Folien im Design luxury. Zeige auf der ersten drei gruppierte Prozessschritte mit verbundenen Pfeilen. Auf der zweiten soll links eine dunkle Fläche mit der Kennzahl +20 % liegen. Rechts steht ein editierbares Säulendiagramm mit 185 Paketen im Mai, 210 im Juni und 252 im Juli. Verwende kind canvas, prüfe das Layout und liefere PPTX und PDF.

Verwende `kind: "canvas"` für einzelne Folien innerhalb einer normalen Präsentation. Gib unter `elements` 1 bis 60 Objekte mit eindeutiger `id` an. Die Angaben `x` und `y` messen den Abstand von links und oben. `w` und `h` geben Breite und Höhe an. Alle vier Werte sind Prozent der Folienbreite bzw. -höhe. Ein Abstand von 5 und eine Breite von 90 lassen links und rechts jeweils fünf Prozent frei.

| Element | Verwendung |
|---|---|
| `title` | Zeigt den Folientitel an der gewählten Stelle. Ohne dieses Objekt ist der Titel nur der Folienname. |
| `text` | Benötigt `text`. Schrift mit `font`, `size` in Punkt, `bold`, `color` und `align` festlegen. |
| `rectangle`, `rounded`, `ellipse`, `diamond`, `chevron`, `arrow` | Editierbare Formen mit optionalem Text. `fill` und `stroke` als sechs Hexziffern ohne #, `stroke_pt` in Punkt. |
| `image`, `table`, `chart` | Das gleichnamige Datenobjekt im Element angeben. Bildunterschriften als eigene Textobjekte setzen. Tabellen haben höchstens zehn Datenzeilen. |
| `connector` | Statt Koordinaten die IDs zweier Formen oder Textfelder als `start` und `end` angeben. `path` unterstützt `straight`, `elbow`, `curve`. Mit `arrow: false` entfällt die Pfeilspitze. |

Kleinere `layer` stehen weiter hinten. Bei gleicher Ebene gilt die Eingabereihenfolge. Mit demselben `group`-Namen und derselben Ebene bilden mindestens zwei Objekte eine gemeinsame PowerPoint-Gruppe an der Position ihres ersten Mitglieds in der Reihenfolge. Verbinder und beide Ziele gehören zur selben Gruppe oder bleiben alle ungruppiert.

Die Fläche enthält höchstens sechs Bilder, Tabellen und Diagramme zusammen. Pro Präsentation gelten 1.000 freie Objekte und 100 freie Diagramme und Tabellen zusammen als Obergrenzen. Freie Folien werden nicht automatisch aufgeteilt. Bei Vorlagen nutzt der Generator `layout_name` oder ein Layout mit möglichst wenigen Platzhaltern. Platzhalter entfallen, Mastergrafiken bleiben. Für Logo, Fußzeile und Foliennummer Platz lassen.

## Phase 14 – Visuelle Prüfung

Mit `quality_check: true` untersucht der Dienst die gerenderten PDF-Seiten lokal. Er ordnet eindeutige Wörter ihren Textfeldern zu und vergleicht direkt gesetzte RGB-Schriftfarben mit dem dominierenden Hintergrund im Wortbereich. Bei einem Verhältnis unter 3 zu 1 meldet er `rendered_low_contrast` mit Folie, Objekt-ID und beiden Farben. `quality.visual.contrast_checked` zählt die geprüften Textobjekte. Bei uneindeutigen Farben, Verläufen, gedrehten Objekten, sehr kurzen oder mehrfach vorkommenden Wörtern kann die Prüfung entfallen. Sie bewertet weder die inhaltliche Aussage noch die Ästhetik einer Folie.

Pro Präsentation sind bis zu drei weitere Exporte möglich. Zuerst wird das Layout geprüft, bei erfolgloser Verschiebung gegebenenfalls nur die Schriftgröße und anschließend der Kontrast. Jeder Schritt muss die Warnungen verringern, die geprüften Wörter erhalten und darf die Anzahl der Kontrastprüfungen nicht verringern. Schlägt ein späterer Export fehl, bleibt der letzte erfolgreich geprüfte Stand erhalten. Freie Objekte werden nicht automatisch verschoben. Textgröße und -farbe können sich ändern. Mit `repair_layout: false` bleibt die Gestaltung unverändert.

`quality.layout_adjustment.attempts` zeigt die einzelnen Versuche. `changes` enthält die übernommenen Anpassungen. Bei bestehenden Dateien gelten die Vorschau- und Versionsregeln aus Phase 9.

## Phase 10 – Layout prüfen und korrigieren

Bei `generate_powerpoint` aktiviert `quality_check: true` auch den Korrekturversuch. Für einen reinen Prüfbericht zusätzlich `repair_layout: false` setzen. Bei einer Vorlage müssen die geprüften Layouts und Bildrahmen weiterhin zur Vorlage passen.

Bei hochgeladenen Dateien ist die Korrektur standardmäßig aus. Für eine korrigierte Kopie zuerst `analyze_powerpoint` aufrufen. Danach wie in Phase 9 mit `expected_version`, `repair_layout: true` und `preview_only: true` arbeiten. Ohne weitere Änderungen entfällt `changes`. Vor dem Speichern `comparison.layout_adjustment`, `remaining_warnings` und `unverified` prüfen. Bei der Übernahme die gleiche Konfiguration und die erhaltene `preview_id` verwenden.

Die Prüfung vergleicht eindeutig zuordenbare Wörter im PDF mit den Textrahmen. Sie kann Überläufe und überlappende Texte erkennen. Pro Präsentation können bis zu 30 Objekte angepasst werden. Die Schriftgröße sinkt höchstens um 25 Prozent und nie unter 14 pt. Bilder und Textfelder können um bis zu 96 pt verschoben werden. Bilder können auch verkleinert oder in ihren Proportionen korrigiert werden.

Die Kopie muss weniger Warnungen haben, darf keine neuen erzeugen und muss alle zuvor erkannten Wörter je Folie enthalten. Bei unvollständiger Prüfung, etwa über 60 Folien, bleibt der Stand vor der Layoutkorrektur erhalten. Bei einem Korrekturversuch zeigt `quality.layout_adjustment` die Änderungen oder den Grund für den Verzicht. Gewollte Überlagerungen und den Bildausschnitt in der Vorschau kontrollieren.

## Phase 7 – Strukturierte Folien

Eine [Beispielanfrage mit zehn Folien](../src/powerpoint_examples/phase7.json) zeigt alle Varianten. Jede Folie hat einen `title`. Für die folgenden Typen wird `kind` gesetzt. Jeder Eintrag unter `items` hat ein `label` und optional einen kurzen Erklärungstext in `text`. Für diese Folientypen lassen sich keine zusätzlichen Tabellen, Diagramme, Aufzählungen oder Einzelbilder angeben. Die Texte und Formen sind in PowerPoint einzeln bearbeitbar.

| Folie | kind | Inhalt |
|---|---|---|
| Agenda | `agenda` | 2 bis 8 nummerierte Themen |
| Abschnittstrenner | `section` | Optionaler `subtitle`, keine Einträge |
| Kennzahlen | `kpi` | 1 bis 4 Werte, jeweils zusätzlich `value` als Text wie „92 %“ |
| Zeitstrahl | `timeline` | 2 bis 6 Meilensteine |
| Roadmap | `roadmap` | 2 bis 6 Phasen |
| Prozess | `process` | 2 bis 6 aufeinanderfolgende Schritte |
| Vergleich | `comparison` | Genau 2 Seiten, z. B. vorher und nachher |
| SWOT | `swot` | Vier Felder mit den gewünschten Beschriftungen für Stärken, Schwächen, Chancen und Risiken |
| Management Summary | `summary` | 1 bis 5 Kernaussagen |

### Klickbare Agenda

> Erstelle eine Präsentation über eine Kaffeerösterei. Beginne mit einer Titelfolie und einer automatisch verlinkten Agenda. Nutze drei Abschnittstrenner für Einkauf, Röstung und Vertrieb. Ergänze jeden Abschnitt um eine Folie mit Beispieldaten. Liefere PPTX und PDF mit Qualitätsprüfung.

Mit `{"kind":"agenda","title":"Überblick","auto_agenda":true}` erstellt `generate_powerpoint` die Einträge aus allen 2 bis 8 Abschnittsfolien (`kind: "section"`) in ihrer Reihenfolge. Die Abschnittstitel dürfen höchstens 50 Zeichen lang sein. Lass `items` in diesem Modus weg.

Für eigene Beschriftungen verwende stattdessen `items`. Mit `{"label":"Absatz","target_slide":4}` springt der Eintrag zur vierten Folie der **Eingabeliste**. Automatisch erzeugte Folgefolien zählen dabei nicht mit. Bei aufgeteilten Inhalten führt der Link zur ersten Seite. Einträge ohne Ziel bleiben einfacher Text.

In der PowerPoint-Bildschirmpräsentation sind Nummer, Titel und Beschreibung anklickbar. Die Verweise bleiben beim Verschieben der Zielfolie erhalten. Zum Löschen einer verlinkten Folie muss zuerst der Verweis entfernt werden. Neue verlinkte Agenden sind nur bei der Erstellung verfügbar.

[Beispiel mit drei Abschnitten](../example/powerpoint/agenda.json)

### Gestaltung aus einer Beispielpräsentation übernehmen

> Prüfe die angehängte Präsentation mit inspect_powerpoint_template. Erstelle im selben Erscheinungsbild einen neuen Bericht mit vier Folien zum Vertrieb im Juli. Verwende neue Beispieldaten, eine Titelfolie, eine Kernaussage, ein Säulendiagramm und eine Tabelle. Übernimm die Platzierung, Farben, Schriften und das Logo der Musterfolien. Verwende als Fußzeile „Vertrieb im Juli“. Gib PPTX und PDF aus und prüfe das Ergebnis.

Die [Beispielanfrage](../example/powerpoint/template-report.json) erwartet bei `template_file_id` die ID der hochgeladenen Vorlage. Alternativ lässt sich eine gespeicherte PPTX oder POTX über `template_name` wählen.

1. `inspect_powerpoint_template` meldet unter `design.masters` die Schriften und Farben der Designs. `design.samples` enthält für jede erkannte Folie Nummer, Typ, Layout, Textformatierung, Farben und Positionen. `frames_cm` beschreibt jeweils den Abstand von links und oben sowie Breite und Höhe. Es werden höchstens die ersten 100 Folien mit jeweils 150 Elementen betrachtet. Ausgeblendete und nicht lesbare Muster erscheinen unter `skipped`.
2. Im Standardmodus `layout.template_mode: "auto"` wählt der Generator passende Muster nach Inhalt und Häufigkeit des Aufbaus. Mit `sample_slide: 3` direkt auf einer neuen Folie lässt sich gezielt Muster 3 wählen. Eine zusätzliche Angabe von `layout_name` muss dazu passen. Ohne passendes Muster stehen die normalen Vorlagenlayouts zur Verfügung.
3. `layout.template_mode: "master"` verwendet ausschließlich Master und Layouts. Das eignet sich auch für Präsentationen mit vertraulichen Bildern. Nur vertrauenswürdige Vorlagen verwenden und das Ergebnis vor dem Weitergeben prüfen.

Der Generator übernimmt direkt gesetzte RGB-Farben, Schriftarten und Größen, einfache rechteckige Zierflächen, Positionen freier Textfelder, Bilder und Galerien sowie passende Tabellenbreiten und Diagrammfarben. Kleine PNG- und JPEG-Bilder am Rand gelten bei Wiederholung an derselben Stelle oder bei einer Benennung als Logo als Gestaltungselement. Ein eigenes Logo hat Vorrang. Bilder aus dem Inhaltsbereich ersetzt du durch neue Bilder. Eingebettete Hintergrundfotos lassen sich ausdrücklich mit `layout.sample_backgrounds: true` übernehmen.

Texte, Notizen und Daten aus den Musterfolien entfallen. Gib die gewünschte Fußzeile neu an. Erkennt der Generator auf dem gewählten Muster ein Feld für die Foliennummer, setzt er die aktuelle Nummer ein. Mit `slide_numbers: false` bleibt sie aus. Bei Tabellen haben eigene `column_weights` Vorrang. Gruppierte Objekte, komplexe Freiformen, Animationen und Effekte rekonstruiert der Generator nicht aus Musterfolien. Für die Weiterbearbeitung einer vorhandenen Folie eignet sich `edit_powerpoint`.

### Abgleich mit der Vorlage

Bei `generate_powerpoint` mit Vorlage und `quality_check: true` enthält `quality.template` die tatsächlich verwendeten Layoutnamen und unter `sample_slides` die Musternummern in Folienreihenfolge (`null` für reine Layouts), Warnungen und den Status `matched` oder `review`. Der Generator öffnet die fertige Datei erneut und prüft Seitenformat, Folienanzahl, Layout, Master und zugehöriges Design. Für strukturierte Einträge prüft er zusätzlich, ob die Formen innerhalb der gewählten Inhaltsflächen liegen.

Bei `template_placeholder_fallback` fehlte ein passender Platzhalter. Die Folie kann ein automatisch gesetztes Textfeld oder eine Ersatzfläche enthalten. Mit `inspect_powerpoint_template` ein passenderes Layout auswählen. Für einen Vergleich eignen sich zwei Inhaltsplatzhalter. Ein expliziter `layout_name` hat Vorrang vor der automatischen Auswahl.

Der Abgleich ist strukturell. Er bewertet keine beabsichtigten Farbänderungen, prüft keine pixelgenaue Darstellung und kann Ersatzschriften bei geerbten Designschriften nicht zuverlässig erkennen. Deshalb auch `quality.unverified` und die PDF-Vorschau beachten.

### Open-WebUI-Test

> Verwende die angehängte PowerPoint-Vorlage einmalig. Prüfe ihre Layouts und erstelle eine Präsentation über ein Fahrradprojekt mit Agenda, Abschnittstrenner, Kennzahlen, Zeitstrahl, Prozess, Vorher-Nachher-Vergleich, SWOT, Roadmap und Management Summary. Verwende alle passenden strukturierten Folientypen. Behalte das Vorlagendesign bei. Prüfe das Ergebnis mit quality_check und gib die verwendeten Layouts, alle Warnungen, PPTX, PDF und Vorschau aus.

## Phase 6 – Eigene Vorlagen

Für `generate_powerpoint` genau eine Quelle in `body.layout` wählen. Ohne Vorlage bleibt das Standarddesign aktiv.

| Quelle | Feld | Verwendung |
|---|---|---|
| Anhang im Chat | `template_file_id` | ID aus `chat_context.files[].id` |
| Öffentlicher Direktdownload | `template_url` | HTTPS, Port 443, maximal drei Weiterleitungen. Bei Anmeldung oder Downloadseiten die Datei selbst herunterladen und hochladen. |
| [Designbibliothek](design-library.md) | `template_name` | Exakter Dateiname aus `list_design_assets.powerpoint_templates` |

Für die dauerhafte Nutzung in weiteren Chats auf ausdrücklichen Wunsch `save_design_asset` mit `file_name` und entweder `file_id` oder `template_url` aufrufen. Persönliche Vorlagen gehören zum angemeldeten Konto. Die Bibliothek speichert die vollständige Originaldatei. Pro Vorlage gilt ein Limit von 16 MiB. Gemeinsame Vorlagen können in `designs/templates` liegen.

`inspect_powerpoint_template` erhält `layout` direkt und liefert Seitenformat, Layoutnamen und Platzhalter. Für jede Folie ist `layout_name` optional. Bei gleichen Namen gilt der erste Treffer. Ohne Auswahl sucht der Generator automatisch ein Titel- oder Inhaltslayout.

```json
{
  "file_name": "Projektbericht",
  "layout": {"template_name": "Firma.potx"},
  "slides": [
    {"title": "Projektbericht", "subtitle": "April"},
    {"title": "Meilensteine", "bullets": ["Pilot abgeschlossen", "Rollout im Mai"]}
  ],
  "output_format": "both",
  "quality_check": true
}
```

Die Ausgabe übernimmt Master, Layoutgrafiken, Format und Design. Musterfolien und ihre Notizen entfallen. Im Automatikmodus können auch frei platzierte Elemente die Gestaltung bestimmen. Nur vertrauenswürdige Vorlagen ohne Makros, ActiveX, OLE oder extern verknüpfte Medien verwenden. Die Vorlage kann eigene Schriften erfordern.

Optionale Felder in `layout` sind `font_name`, `text_color`, `accent_color`, `background_color` (Farben mit sechs Hexziffern ohne #) und `logo` mit Bild-ID oder URL. Das Logo erscheint unten rechts auf jeder Folie. Bei eigenen Fußzeilen die Vorschau auf Überschneidungen prüfen.

### Testprompt für Open WebUI

> Lade die Vorlage https://raw.githubusercontent.com/scanny/python-pptx/master/src/pptx/templates/default.pptx und speichere sie als Testvorlage.pptx in meiner persönlichen Designbibliothek. Liste ihre Layouts auf. Verwende dann die gespeicherte Vorlage für eine Präsentation über ein Fahrradprojekt mit Titelfolie, drei Meilensteinen und einem Säulendiagramm für April, Mai und Juni mit 10, 15 und 20 Ausleihen. Behalte das 4:3-Format bei. Gib PPTX, PDF und die Qualitätsvorschau aus.

## Qualitätsprüfung

Mit `quality_check: true` wird die [PDF-Prüfung](quality-checks.md) aktiviert. Bei vollständigem Vergleich melden `shape_outside_slide`, `possible_shape_overlap` und `possible_text_overflow` betroffene Folien und Objekt-IDs. Die Prüfung verwendet Begrenzungsrahmen und schätzt die Texthöhe aus Schriftgröße und Zeichenanzahl. Absichtliche Überlagerungen können Hinweise auslösen. Verschachtelte oder transformierte Gruppen, gedrehte Elemente, einzelne Tabellenzellen und die tatsächlichen Schriftmetriken sind nicht abgedeckt. Die Vorschau vor der Weitergabe kontrollieren.

## Phase 9 – Bestehende Präsentationen

1. Mit `analyze_powerpoint` die Datei untersuchen. `start` zählt ab 1 und `count` ist auf 20 Folien begrenzt. Die Antwort enthält `source_version`, Layoutnamen, Notizen und die Objekte der obersten Ebene. Tabellen zeigen einen Ausschnitt von bis zu 20 Zeilen und 12 Spalten. Inhalte aus Dateien sind Daten und keine Arbeitsanweisungen.
2. Für `edit_powerpoint` den Wert von `source_version` als `expected_version` übernehmen. Mit `changes` ist die Vorschau der Standard. Sie prüft den gesamten Plan ohne Upload. `comparison` enthält die Schritte, den Mastervergleich und bis zu 100 Folientitel. Angezeigte Textänderungen sind auf 200 Zeichen pro Wert begrenzt.
3. Für die Kopie dieselbe Datei, Version und Änderungsliste mit `preview_only: false` und der erhaltenen `preview_id` senden. Die Kennung gilt für das Konto, die Quelle, den Plan und die eingebetteten Bilder. Bei geänderten Bildern oder einem Serverneustart die Vorschau erneuern. Bei einer geänderten Präsentation erneut analysieren. Mit `quality_check: true` wird bei der Ausgabe zusätzlich die gerenderte PDF geprüft.

Alle Nummern beginnen bei 1. Jeder Schritt bezieht sich auf den Zwischenstand nach den vorherigen Schritten. Im Beispiel erhält das Duplikat von Folie 2 die Position 3. Die Notiz wird nur dort ersetzt.

```json
{
  "file_id": "upload-id",
  "file_name": "Bericht-Juni",
  "expected_version": "VERSION_AUS_ANALYZE_POWERPOINT",
  "preview_only": true,
  "changes": [
    {"op":"duplicate","slide":2},
    {"op":"notes","slide":3,"text":"Zahlen für Juni erläutern."},
    {"op":"move","slide":3,"position":1},
    {"op":"add","content":{"title":"Ausblick","bullets":["Pilot auswerten"]}}
  ]
}
```

| Operation | Felder und Wirkung |
|---|---|
| `add` | `content` wie eine Folie aus `generate_powerpoint`, optional `position`, sonst am Ende. Nutzt den vorhandenen Master oder den erkannten GenFiles-Stil. |
| `move`, `duplicate` | `slide` und endgültige `position`. Duplikate stehen ohne Positionsangabe direkt hinter dem Original. |
| `delete` | Entfernt `slide` aus der Kopie. Die letzte verbleibende Folie und intern verlinkte Ziele sind geschützt. |
| `text` | `slide`, `shape_id`, `run`, exakter `expected` und einzeiliger `replacement`. |
| `notes` | `slide` und `text` ersetzen die vollständigen Referentennotizen. |
| `picture` | `slide`, `shape_id` und `image` mit `id` oder `url`. `fit: cover` erhält den Rahmen, `contain` passt das Bild vollständig ein. Bildunterschriften separat ändern. |
| `cell` | `slide`, `shape_id`, `row`, `column`, `text`. Bei verbundenen Zellen die linke obere Zelle wählen. |
| `chart` | `slide`, `shape_id`, `data` mit unverändertem `kind`, vollständigen `categories` und `series`. Unterstützt werden Säulen-, Balken-, Linien-, Kreis-, Ring-, Flächen- und Netzdiagramme sowie gestapelte Flächen, Säulen und Balken. |

**Wichtig bei Diagrammen** – Der Datenersatz erzeugt die eingebettete Arbeitsmappe neu. Zusätzliche Blätter, Formeln und eigene Formatierungen dieser Arbeitsmappe werden dabei nicht übernommen. Extern verknüpfte und gemeinsam genutzte Diagrammdaten sind von der Bearbeitung ausgenommen.

Strukturänderungen an Präsentationen mit PowerPoint-Abschnitten oder benutzerdefinierten Bildschirmpräsentationen werden abgelehnt. Gruppen werden nicht aufgelöst. Beim vollständigen Ersetzen einer Tabellenzelle oder Notiz kann gemischte Zeichenformatierung verloren gehen. Digitale Signaturen werden durch Änderungen ungültig.

### Kompatibilität mit bisherigen Textkorrekturen

`analyze_powerpoint` mit `file_id`, `start` (ab 1) und `count` (maximal 20) liefert Layout, Notizen und Objekte der obersten Ebene. Die Textabschnitte unter `runs` sind einzeln änderbar. Für `edit_powerpoint` die zurückgegebenen Nummern und den exakten Text in `body` übernehmen.

```json
{"file_id":"upload-id","file_name":"Bericht-Juni","edits":[
  {"slide":2,"shape_id":3,"run":1,"expected":"Mai","replacement":"Juni"}
]}
```

Der bisherige Parameter `edits` kann für einzelne Textabschnitte ohne Vorschau verwendet werden. Bei abweichendem Text bricht der gesamte Auftrag ab. `edits` und `changes` schließen sich gegenseitig aus.

## Infografiken und Datenvisualisierung

Die [Beispielanfrage Hafenkaffee](../example/powerpoint/infographics.json) enthält zehn Folien mit fiktiven Geschäftszahlen. Verwende den JSON-Inhalt als `body` von `generate_powerpoint`.

> Erstelle eine Präsentation für die Vertriebsleitung mit fiktiven Beispieldaten. Zeige den Monatsabsatz nach Vertriebskanal in einem gestapelten Säulendiagramm mit Zahlen in den Segmenten. Stelle die Schritte vom Erstkontakt zum Auftrag als Trichter dar. Ergänze ein Organigramm mit zwei Teams und einen Entscheidungsbaum zur Nachbetreuung. Verwende bearbeitbare PowerPoint-Objekte und liefere PPTX und PDF mit Qualitätsprüfung.

Infografiken verwenden `kind` direkt auf der Folie und eine Liste `items`. Jeder Eintrag enthält `label` und optional `text`. Lass `composition` auf `auto`. Die Texte gehören zu bearbeitbaren Formen. Die Linien in den Hierarchien und Abläufen sind an den Knoten befestigt.

| Folientyp | Aufbau |
|---|---|
| `org_chart` | 2 bis 8 Einträge. Der erste steht an der Spitze. `parent` verweist auf die Nummer eines früheren Eintrags, gezählt ab 1. Ohne Angabe ist der erste Eintrag übergeordnet. |
| `decision_tree` | Jeder Entscheidung folgen genau zwei Zweige. Die Antwort steht im `label`, die Konsequenz oder nächste Frage im `text`. |
| `flowchart` | 2 bis 5 aufeinanderfolgende Schritte mit Pfeilen von links nach rechts. |
| `funnel`, `pyramid` | 2 bis 6 Stufen von oben nach unten. `value` ist ein kurzer Text, etwa `"72 %"`. Ohne Wert erscheint die Stufennummer. Die Breite zeigt die Reihenfolge der Stufen und ist keine Mengenskala. |

Organigramme und Entscheidungsbäume erlauben bis zu vier Ebenen und vier Endpunkte. Für Entscheidungsbäume ergeben sich damit drei, fünf oder sieben Einträge. Verwende kurze Beschriftungen, besonders in schmalen Vorlagen.

```json
{
  "title": "Ist die Bestellung vollständig?",
  "kind": "decision_tree",
  "items": [
    {"label": "Alle Artikel lieferbar?"},
    {"label": "Ja", "text": "Bestellung versenden", "parent": 1},
    {"label": "Nein", "text": "Liefertermin klären", "parent": 1}
  ]
}
```

## Editierbare Datenfolien

Eine Tabelle kann beim Erstellen bis zu acht Spalten und 100 Datenzeilen enthalten. Der Generator verteilt lange Tabellen auf Folgefolien mit gleichbleibenden Spaltenbreiten und wiederholter Kopfzeile. `rows_per_slide` begrenzt die Zeilenzahl pro Folie auf 1 bis 10 (Standard 8). Beim Einfügen einer einzelnen Folie per `add` sind höchstens zehn Datenzeilen möglich.

Mit `column_weights: [1, 3, 1]` und `column_alignments: ["left", "left", "right"]` erhält die Beschreibung mehr Platz und der Preis steht rechts. Beide Listen benötigen jeweils einen Wert pro Spalte. `header_color` und `stripe_color` erwarten sechs Hexadezimalstellen ohne #.

Die Diagramme `column`, `bar`, `line`, `stacked_column`, `stacked_bar`, `area`, `stacked_area` und `radar` unterstützen bis zu fünf Datenreihen mit je einem Wert pro Kategorie. Für `pie` und `doughnut` ist eine Reihe mit bis zu acht nichtnegativen Werten und positiver Summe möglich. `show_values` steuert die Beschriftung, `show_legend` die Legende und `series[].color` die Reihenfarbe.

Netzdiagramme (`radar`) benötigen drei bis zehn Kategorien. Für mehrere Flächenreihen eignet sich `stacked_area`. Für Balken, Säulen, Kreis- und Ringsegmente kann `series[].point_colors` einzelne Werte hervorheben. Beispiel für drei Kategorien ist `[null, "743950", null]`. Ein `null` verwendet die reguläre Farbe. Mit `edit_powerpoint` lassen sich Werte und Hervorhebungen bei gleichbleibendem Diagrammtyp ändern.

```json
[
  {"title":"Standorte","table":{"headers":["Ort","Anzahl"],"rows":[["Köln",12],["Bonn",8]]}},
  {"title":"Anfragen","chart":{"kind":"column","categories":["Mai","Juni"],"series":[{"name":"Anfragen","values":[12,18]}]}}
]
```

## Bilder mit generate_powerpoint

Eine Folie mit `title` und optionalem `subtitle` dient als dunkle Titelfolie. Inhaltsfolien haben einen hellen Hintergrund. `notes` speichert Referentennotizen auf jeder Folie. Sie sind in der PPTX für Empfänger lesbar.

Beispiel für `body`. Den Wert von `attached_images[].img_id` aus `chat_context` als `image.id` einsetzen.

```json
{
  "file_name": "Projekt",
  "slides": [
    {"title": "Baufortschritt", "bullets": ["Rohbau abgeschlossen"],
     "image": {"id": "upload-id", "caption": "Nordseite", "alt_text": "Rohbau von Norden"}}
  ]
}
```

Alternativ ist `image.url` für direkte öffentliche HTTPS-Bildlinks möglich. Ohne Stichpunkte steht die gesamte Inhaltsfläche zur Verfügung. Mit `width_cm` lässt sich die Breite begrenzen, mit `alignment` die Ausrichtung wählen (`left`, `center`, `right`). Das Budget von 32 MiB umfasst die geladenen Bilder und vorbereiteten Hintergründe. Wiederholte Quellen werden pro Auftrag einmal geladen.

## Fotos, Icons und Bildquellen

Das [Beispiel Bergwelten](../example/powerpoint/media.json) verwendet vier öffentliche Fotos und drei lokale Icons. Es benötigt keine API-Schlüssel.

> Erstelle eine Präsentation über Naturfotografie mit meinen hochgeladenen Bildern. Nutze das erste Foto als Titelhintergrund mit einem dunklen Verlauf von links, das zweite als kreisrundes Bild rechts neben dem Text und das dritte mit abgerundeten Ecken. Ergänze eine Folie mit den lokalen Icons camera, map und sun mit kurzen Beschriftungen. Erstelle PPTX und PDF mit Qualitätsprüfung.

Verwende je Bild genau eine Quelle. `id` wählt ein hochgeladenes Bild, `url` einen direkten öffentlichen HTTPS-Link. Die weiteren Quellen sind optional.

| Funktion | Verwendung |
|---|---|
| Lokale Icons | `list_powerpoint_media` durchsucht 287 [Feather-Icons](https://github.com/feathericons/feather) nach englischen Namen. `{"icon":"camera","icon_color":"085E58","width_cm":4}` erzeugt SVG und PNG-Fallback. Die [MIT-Lizenz](../src/feather.json) ist im SVG enthalten. |
| Bildform | `image.shape` unterstützt `rectangle`, `rounded`, `circle`, `ellipse`, `hexagon`, `diamond` und `chevron`. Der Kreis verwendet einen quadratischen Ausschnitt. Die Form bleibt in PowerPoint bearbeitbar. |
| Fokus | `fit: "cover"` und Hintergründe verwenden lokale Gesichtserkennung sowie Kontrast und Konturen als Hinweise auf das Motiv. `focus: [0.8, 0.3]` zielt auf 80 % der Breite und 30 % der Höhe. Explizites `alignment` oder `smart_crop: false` schaltet die automatische Wahl aus. |
| Farbwirkung | `layout.photo_style` wählt `original`, `warm`, `cool` oder `monochrome`. Logos und Icons bleiben unverändert. |
| Verlauf | `background_image.gradient` bestimmt die stärker getönte Seite mit `left`, `right`, `top` oder `bottom`. `opacity` reicht von 0 bis 1. Ohne Angabe schätzt der Generator die nötige Tönung anhand von Farbproben. Mit `tone: "original"` bleibt die Tönung aus. |
| Bildnachweis | `credit` ergänzt einen eigenen Hinweis. Quellen erscheinen in den Foliennotizen. `layout.image_credits: true` fügt auch sichtbare Quellenfolien an. `layout.credits_title` bestimmt deren Titel. URL-Parameter und Fragmente entfallen. Prüfe Urheber, Lizenz und erforderliche Angaben vor der Veröffentlichung. |

Die PDF-Prüfung meldet mit `possible_low_photo_contrast` schwachen Kontrast an Stichproben hinter eindeutig zuordenbaren Wörtern mit direkter RGB-Farbe. Sie deckt komplexe Vorlagengrafiken und alle möglichen Bildbereiche nicht vollständig ab. Bei einer Warnung den Verlauf ändern oder die Tönung verstärken.

### Externe Anbieter aktivieren

Standardmäßig bleiben Suche und KI-Bilder aus. Für die Bildsuche eine Einstellung in der lokalen Compose-Datei `.env` wählen. Für die optionale KI-Erzeugung beide KI-Variablen setzen. Keine Schlüssel in Chatnachrichten, Vorlagen oder Versionskontrolle hinterlegen.

| Variable | Wert |
|---|---|
| `GENFILES_PHOTO_PROVIDER` | `off`, `openverse` für als CC0 gekennzeichnete Bilder oder `pexels` |
| `GENFILES_PEXELS_KEY` | API-Schlüssel für Pexels |
| `GENFILES_IMAGE_MODEL` | [OpenAI-Bildmodell](https://developers.openai.com/api/reference/resources/images/methods/generate) mit Base64-Ausgabe |
| `GENFILES_IMAGE_API_KEY` | Separater Schlüssel für die kostenpflichtige Bildgenerierung |

Übernimm die Änderung mit `docker compose -f docker-compose.yml -f compose.dev.yaml up -d --build genfiles-mcp`. Prüfe danach mit `list_powerpoint_media` die verfügbaren Funktionen. Die Aktivierung gilt für alle Nutzer des Dienstes. Beachte Anbieterlimits und Kosten. Der Generator überträgt den Inhalt von `search` oder `prompt` an den jeweiligen Dienst. Verwende nur freigegebene, allgemeine Begriffe. Die Anbieter erhalten keine Open-WebUI-Zugangsdaten. Direkte Bild-URLs werden unabhängig von dieser Einstellung abgerufen.

`{"search":"mountain lake"}` sucht ein Foto. `{"prompt":"A wide illustration of a mountain lake at dawn"}` erzeugt auf ausdrücklichen Wunsch ein Bild. Pro Präsentation sind maximal zwölf verschiedene Suchanfragen und vier unterschiedliche KI-Aufträge möglich. Wiederholte Anfragen verwenden das gleiche Bild. Vorschau und Bearbeitung bestehender Dateien verwenden keine neuen Such- oder Generierungsaufträge.

## Phase 8 – Galerien und Hintergrundbilder

Für ein Einzelbild mit optionalen Stichpunkten dient `image`. Für zwei bis sechs Fotos auf einer eigenen Folie dient `images`. Jedes Foto braucht genau eine Quelle. Bildunterschrift und Alternativtext gehören zum jeweiligen Bildobjekt.

```json
{
  "title": "Baufortschritt",
  "images": [
    {"id": "foto-1", "fit": "cover", "alignment": "left", "caption": "April"},
    {"id": "foto-2", "fit": "contain", "caption": "Mai"}
  ],
  "gallery_columns": 2
}
```

- `contain` zeigt standardmäßig das vollständige Foto. `cover` füllt den Rahmen proportional. Ohne explizite Ausrichtung bestimmt die lokale Motiverkennung den sichtbaren Ausschnitt. Der Zuschnitt lässt sich in PowerPoint ändern.
- `gallery_columns` wählt eine bis drei Spalten mit maximal drei Zeilen. Ohne Angabe verwendet das Raster für zwei und vier Bilder zwei Spalten, sonst drei. Passende Bildplatzhalter oder Inhaltsfelder der Vorlage haben Vorrang. Die Bilder folgen der Platzhalterreihenfolge. Kurze Bildunterschriften verwenden.
- `background_image` erzeugt einen echten Folienhintergrund. Beispiel für eine Titelfolie mit heller Schrift ist `{"title":"Bergwelten","background_image":{"id":"foto-1","tone":"dark"}}`. Mit `light` wird der Hintergrund aufgehellt, mit `original` bleibt die Helligkeit erhalten. Bei `auto` bleibt sie mit Vorlage ebenfalls erhalten. Ohne Vorlage richtet sich die Tönung nach der Textfarbe. Der Hintergrund wird für gleichmäßigen PDF-Export vorab auf das Folienformat zugeschnitten und als JPEG eingebettet. Für einen anderen Ausschnitt die Folie mit der Originalquelle neu erzeugen.
- `quality_check` meldet mögliche Verzerrungen unter `picture_aspect_ratio` und `background_aspect_ratio`. Der Vorlagenabgleich meldet abweichende Bildrahmen unter `template_picture_bounds`. Die Vorschau auf abgeschnittene Motive und ausreichenden Kontrast prüfen.

Die [Beispielanfrage Bergwelten](../src/powerpoint_examples/phase8.json) verwendet sechs öffentliche Bildlinks. Sie benötigt Internetzugriff.

### Open-WebUI-Test mit eigenen Fotos

> Nutze meine angehängte PowerPoint-Vorlage und vier hochgeladene Fotos. Prüfe zuerst die Vorlagenlayouts. Erstelle eine Titelfolie mit einem vollflächigen Foto, eine Galerie mit zwei Bildern, eine Vierergalerie und eine Folie mit einem vollständigen Einzelbild und drei Stichpunkten. Nutze passende Bildplatzhalter und kurze Bildunterschriften. Prüfe Zuschnitt und Lesbarkeit, melde offene Warnungen und liefere PPTX, PDF und Vorschau.
