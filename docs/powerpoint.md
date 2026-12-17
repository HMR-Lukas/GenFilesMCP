# PowerPoint im GenFilesMCP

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

Die Ausgabe übernimmt Master, Layoutgrafiken, Format und Design. Musterfolien und ihre Notizen entfallen. Liegt das Design ausschließlich in frei platzierten Objekten auf Musterfolien, bleiben diese nur bei einer Bearbeitung mit `edit_powerpoint` erhalten. Nur vertrauenswürdige Vorlagen ohne Makros, ActiveX, OLE oder extern verknüpfte Medien verwenden. Die Vorlage kann eigene Schriften erfordern.

Optionale Felder in `layout` sind `font_name`, `text_color`, `accent_color`, `background_color` (Farben mit sechs Hexziffern ohne #) und `logo` mit Bild-ID oder URL. Das Logo erscheint unten rechts auf jeder Folie. Bei eigenen Fußzeilen die Vorschau auf Überschneidungen prüfen.

### Testprompt für Open WebUI

> Lade die Vorlage https://raw.githubusercontent.com/scanny/python-pptx/master/src/pptx/templates/default.pptx und speichere sie als Testvorlage.pptx in meiner persönlichen Designbibliothek. Liste ihre Layouts auf. Verwende dann die gespeicherte Vorlage für eine Präsentation über ein Fahrradprojekt mit Titelfolie, drei Meilensteinen und einem Säulendiagramm für April, Mai und Juni mit 10, 15 und 20 Ausleihen. Behalte das 4:3-Format bei. Gib PPTX, PDF und die Qualitätsvorschau aus.

## Qualitätsprüfung

Mit `quality_check: true` wird die [PDF-Prüfung](quality-checks.md) aktiviert. Bei vollständigem Vergleich melden `shape_outside_slide`, `possible_shape_overlap` und `possible_text_overflow` betroffene Folien und Objekt-IDs. Die Prüfung verwendet Begrenzungsrahmen und schätzt die Texthöhe aus Schriftgröße und Zeichenanzahl. Absichtliche Überlagerungen können Hinweise auslösen. Gruppen, gedrehte Elemente, einzelne Tabellenzellen und die tatsächlichen Schriftmetriken sind nicht abgedeckt. Die Vorschau vor der Weitergabe kontrollieren.

## Bestehende Präsentationen

`analyze_powerpoint` mit `file_id`, `start` (ab 1) und `count` (maximal 20) liefert Layout, Notizen und Objekte der obersten Ebene. Die Textabschnitte unter `runs` sind einzeln änderbar. Für `edit_powerpoint` die zurückgegebenen Nummern und den exakten Text in `body` übernehmen.

```json
{"file_id":"upload-id","file_name":"Bericht-Juni","edits":[
  {"slide":2,"shape_id":3,"run":1,"expected":"Mai","replacement":"Juni"}
]}
```

Bei abweichendem Text bricht der gesamte Auftrag ab. Änderungen werden als Kopie ausgegeben. Ein Ersatz ist einzeilig. Gruppierte Objekte, Tabellenzellen, Diagrammdaten und Notizen sind von der Textbearbeitung ausgenommen. Digitale Signaturen werden durch Änderungen ungültig.

## Editierbare Datenfolien

Pro Folie eine Tabelle (bis zu acht Spalten und zehn Datenzeilen) oder ein Diagramm (`column`, `bar`, `line`). Jede der bis zu fünf Reihen muss für jede Kategorie einen Wert enthalten. Kurze Beschriftungen verwenden.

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

Alternativ ist `image.url` für direkte öffentliche HTTPS-Bildlinks möglich. Pro Folie ist ein Bild vorgesehen. Es bleibt vollständig sichtbar. Ohne Stichpunkte steht die gesamte Inhaltsfläche zur Verfügung. Mit `width_cm` lässt sich die Breite begrenzen, mit `alignment` die Ausrichtung wählen (`left`, `center`, `right`). Die Präsentation darf bis zu 32 MiB Bilddaten enthalten. Wiederholte Quellen werden pro Auftrag einmal geladen.
