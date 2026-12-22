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

## Google-Tabelle einrichten

1. Neue Google-Tabelle anlegen, dann **Erweiterungen → Apps Script**, Inhalt von `google/Code.gs` einfügen, speichern.
2. Tabelle neu laden, Menü **Hochzeit → Einrichten (einmalig)**, Zugriff erlauben.
3. **Bereitstellen → Neue Bereitstellung → Web-App**, «Ausführen als: Ich», «Zugriff: Jeder».
4. Die Web-App-Adresse in `config.js` eintragen.
5. Im Blatt «Einstellungen» die Website-Adresse eintragen, dann **Hochzeit → Links erstellen**.
