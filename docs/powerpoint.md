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
