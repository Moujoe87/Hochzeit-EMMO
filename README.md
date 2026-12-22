# Hochzeit Emeline & Moritz

Persönliche Einladung und Anmeldung für die Hochzeit am 2. Oktober 2027 in Saint-Paul, La Réunion.

Die Seite wird über GitHub Pages veröffentlicht. Jeder Gast bekommt einen eigenen Link (`?t=…`).
Die Gästeliste liegt nicht hier, sondern in der Google-Tabelle der Hochzeit. Die Seite lädt pro Link
nur die Angaben dieses einen Gastes.

## Aufbau

- `index.html` – die Einladung (Deutsch, Französisch, Kréol) mit Reise-FAQ
- `img/` – Fotos, Plakate und Karte
- `config.js` – Adresse der Google-Web-App (wird nach dem Einrichten eingetragen)
- `google/Code.gs` – das Skript für die Google-Tabelle: liefert die Gästedaten, speichert Antworten
  und verschickt die Anmeldebestätigung per E-Mail

## Google einrichten

1. Auf script.google.com ein **neues Projekt** anlegen, den Inhalt von `google/Code.gs` einfügen und speichern.
2. Oben die Funktion **setup** wählen und **Ausführen**. Den Zugriff erlauben
   («App nicht überprüft» → «Erweitert» → «Zu … wechseln» → «Zulassen»).
   Das Skript legt die Tabelle «Hochzeit Anmeldung» mit zwei Testgästen in Google Drive an;
   der Link steht im Ausführungsprotokoll.
3. **Bereitstellen → Neue Bereitstellung → Web-App**, «Ausführen als: Ich», «Zugriff: Jeder».
   Die Web-App-Adresse in `config.js` eintragen.
4. In der Tabelle im Blatt «Einstellungen» die Website-Adresse eintragen, dann im Skript die Funktion
   **makeLinks** ausführen.
