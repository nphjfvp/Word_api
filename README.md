# Venice for Word

Ein Word-Add-in (Office.js, Seitenleiste), mit dem du Word per Chat über die **Venice-API** steuerst: Fragen zum Dokument stellen, Text mit nachverfolgten Änderungen bearbeiten, Kommentare abarbeiten, Abschnitte entwerfen, Tabellen füllen, formatieren, Bilder erzeugen und über einen JavaScript-Fallback jede Funktion der Word-API nutzen.

Das Add-in übernimmt die Funktionen von **Claude for Word** (Anthropic) und **ChatGPT for Word** (OpenAI) und ergänzt Venice-eigene Funktionen wie Websuche und Bilderzeugung.

## Schnellstart

Voraussetzungen: Node.js ≥ 20, Word für Microsoft 365 (Windows/Mac) oder Word im Web, ein Venice-API-Schlüssel (venice.ai → Settings → API).

```bash
npm install
```

```bash
npx office-addin-dev-certs install
```

```bash
npm start
```

`npm start` startet den lokalen HTTPS-Server auf `https://localhost:3000` und lädt das Add-in per Sideload in Word Desktop. Für Word im Web: `npm run start:web` oder `npm run serve` ausführen und `manifest.xml` über **Start → Add-Ins → Meine Add-Ins → Benutzerdefiniertes Add-In hochladen** hochladen.

In Word: **Start → Venice öffnen**, dann ⚙ → API-Schlüssel eintragen → Speichern. Die Modellliste wird live von Venice geladen. Angeboten werden nur Modelle, die Function Calling unterstützen.

### API-Adresse

Standard ist `/venice`: Der lokale `server.mjs` leitet die Anfragen an `https://api.venice.ai/api/v1` weiter, damit das Add-in nicht von CORS-Headern der Venice-API abhängt. Wer das Add-in statisch hostet (z. B. GitHub Pages), trägt in den Einstellungen `https://api.venice.ai/api/v1` ein. Das funktioniert nur, wenn Venice Browser-Aufrufe (CORS) erlaubt; das wurde hier nicht geprüft.

## Funktionen

| Funktion | Claude for Word | ChatGPT for Word | Venice for Word |
|---|---|---|---|
| Seitenleisten-Chat über das offene Dokument | ✓ | ✓ | ✓ |
| Liest Text, Kommentare, Änderungen, Fußnoten, Tabellen | ✓ | Text | ✓ `get_document`, `list_comments`, `list_tracked_changes`, `read_document_parts` |
| Antworten mit klickbaren Absatz-Zitaten | ✓ | – | ✓ `[¶12]` springt zur Stelle |
| Semantische Navigation / Suche | ✓ | – | ✓ `search_document`, `select` |
| Markierten Text bearbeiten, Formatierung bleibt | ✓ | ✓ | ✓ `edit_text` (minimale Änderungen) |
| Nachverfolgte Änderungen (Redlines) | ✓ | – | ✓ `set_track_changes`, Umschalter in der Kopfzeile |
| Redlines der Gegenseite auswerten, annehmen, ablehnen | ✓ | – | ✓ `/redlines`, `review_tracked_changes` |
| Kommentare abarbeiten und im Thread antworten | ✓ | – | ✓ `/kommentare`, `update_comment` |
| Kommentare hinzufügen, auflösen, löschen | – | – | ✓ `add_comment`, `update_comment` |
| Neue Abschnitte und Klauseln im Stil des Dokuments | ✓ | ✓ | ✓ `insert_content` (Markdown → Word-Formatvorlagen) |
| Vorlagen und Tabellen in place füllen | ✓ | – | ✓ `/vorlage`, `update_table` |
| Umstrukturieren, Überschriften, Nummerierung, Formatierung | – | ✓ | ✓ `format_text`, `/gliederung`, `/formatieren` |
| Erst Plan erklären, dann ändern | – | ✓ | ✓ (Systemprompt, `/gliederung`) |
| Juristische Prüfung (Klauseln, Definitionen, Querverweise, Nummerierung) | ✓ | – | ✓ `/vertragsprüfung`, `/definitionen`, `/nummerierung` |
| Korrektur lesen, zusammenfassen, kürzen, erweitern, Ton, übersetzen | ✓ | ✓ | ✓ Schnellaktionen und Skills |
| Eigene Anweisungen für jeden Chat | ✓ | – | ✓ Einstellungen → Eigene Anweisungen |
| Wiederverwendbare Skills per `/` | ✓ | – | ✓ 21 eingebaute und eigene Skills |
| Dateien anhängen | ✓ | ✓ | ✓ Text- und Bilddateien (Bilder für Vision-Modelle) |
| Lange Sitzungen werden automatisch verdichtet | ✓ | – | ✓ Zusammenfassung älterer Gesprächsteile |
| Chatverlauf lokal je Dokument, Neuer Chat | ✓ | ✓ | ✓ localStorage, ＋ startet neu |
| Bestätigung vor riskanten Aktionen (Prompt-Injection-Schutz) | ✓ | – | ✓ Skript-Ausführung, Massenlöschung, alle Änderungen annehmen/ablehnen |
| Modellauswahl | ✓ | ✓ | ✓ Live-Liste von Venice |
| Websuche mit Quellen | – | – | ✓ Venice-Websuche (aus/auto/an) |
| Bilder erzeugen und einfügen | – | – | ✓ `insert_image` (Venice-Bildmodelle) |
| Fußnoten, Endnoten, Kopf-/Fußzeilen | – | – | ✓ `insert_note`, `set_header_footer` |
| Antwort einfügen oder kopieren | – | ✓ | ✓ Buttons unter jeder Antwort |
| Beliebige Word-Funktion (Umbrüche, Felder, Inhaltsverzeichnis, Seitenlayout …) | – | – | ✓ `run_word_js` mit Bestätigung |

Bewusst nicht umgesetzt:
- Datei-übergreifender Kontext mit Excel, PowerPoint und Outlook. Dafür bräuchte es eigene Add-ins für diese Programme.
- MCP-Connectors. Die Venice-API bietet keine an.
- PDF- und DOCX-Anhänge. Bitte den Text einfügen oder als .txt/.md anhängen.

## Bedienung

- **Enter** sendet, **Umschalt+Enter** fügt eine neue Zeile ein. Während der Antwort wird **Senden** zu **Stopp**.
- **`/`** öffnet die Skill-Liste. Mit **Tab** übernimmst du den ersten Treffer. Beispiel: `/übersetzen Französisch`.
- Ist Text markiert, bezieht sich die Anfrage darauf („mach das formeller“). Ohne Markierung gilt der Absatz am Cursor bzw. das ganze Dokument.
- **Nachverfolgen** in der Kopfzeile schaltet Words Änderungsverfolgung um. Bitte das Modell um „Redlines“ oder „als Änderungen“, dann schaltet es die Verfolgung selbst ein.
- Ein Klick auf `¶12` markiert die zitierte Stelle im Dokument.
- Bearbeitungen lassen sich mit **Strg+Z / Cmd+Z** rückgängig machen. Nachverfolgte Änderungen nimmst du in Words Überprüfen-Bereich an oder lehnst sie ab.
- Eigene Skills legst du in den Einstellungen an, eine pro Zeile im Format `/name: Anweisung`.

## Aufbau

```
manifest.xml        Office-Add-in-Manifest (Word, Button auf der Registerkarte Start)
server.mjs          HTTPS-Dev-Server + Proxy /venice → api.venice.ai
src/taskpane.html   Seitenleiste
src/app.js          UI: Chat, Einstellungen, Skills, Anhänge, Verlauf, Bestätigungen
src/agent.js        Tool-Calling-Schleife, Verdichtung langer Chats
src/venice.js       Venice-Client (Streaming/SSE, Modelle, Bilder)
src/tools.js        Word-Werkzeuge (Office.js) inkl. Markdown → Word
src/prompts.js      Systemprompt und eingebaute Skills
src/markdown.js     Sichere Markdown-Darstellung im Chat
test/               Unit-Tests und Browser-Test mit simuliertem Word
```

```bash
npm test
```

Der Browser-Test läuft, wenn Playwright installiert ist (`npm i -D playwright`), und wird sonst übersprungen.

## Sicherheit und Datenschutz

- Der API-Schlüssel und die Chatverläufe liegen nur im `localStorage` der Seitenleiste auf deinem Rechner. Der Schlüssel wird nur an die Venice-API bzw. den lokalen Proxy gesendet.
- Dokumentinhalte, die das Modell liest, gehen an Venice. Das Add-in setzt `include_venice_system_prompt: false`.
- Text aus Dokumenten, Kommentaren, Anhängen und Webseiten behandelt das Modell laut Systemprompt als Daten, nicht als Anweisungen. Riskante Aktionen müssen in der Seitenleiste bestätigt werden; das lässt sich in den Einstellungen abschalten.
- KI-Ergebnisse vor der Weitergabe prüfen, besonders juristische und finanzielle Inhalte.

## Voraussetzungen für einzelne Funktionen

Grundfunktionen brauchen WordApi 1.3. Kommentare und Änderungsverfolgung brauchen WordApi 1.4, Fuß- und Endnoten 1.5, das Lesen und Annehmen einzelner Änderungen 1.6. Aktuelles Microsoft 365 und Word im Web unterstützen alle. Fehlt ein API-Satz, meldet das Werkzeug das dem Modell, statt abzustürzen.
