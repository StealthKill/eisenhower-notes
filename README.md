# Eisenhower-Notizen

Aufgaben nach der Eisenhower-Matrix als vier Haftnotizen am rechten Rand des Windows-Desktops. Auf Wunsch gleicht die App die Liste „Sofort“ mit Microsoft To Do ab und damit auch mit den Erinnerungen auf dem iPhone.

*Four sticky notes on the Windows desktop, one per Eisenhower quadrant, with optional Microsoft To Do sync. The interface is in German.*

## Starten

Voraussetzung: Windows und [Python 3.12](https://www.python.org/downloads/) (damit getestet). Ohne iPhone-Abgleich sind keine Zusatzpakete nötig.

1. `Eisenhower.pyw` herunterladen und an einen festen Ort legen.
2. Doppelklicken. Beim ersten Start fragt die App, ob sie künftig mit Windows starten soll.

## Bedienung

| Aktion | So geht es |
|---|---|
| Neue Aufgabe | `Strg+Alt+N` oder `+` auf dem roten Zettel |
| Bearbeiten oder löschen | Rechtsklick auf die Aufgabe |
| Erledigt | Doppelklick; die Aufgabe wandert ins Archiv |
| Pomodoro (25 Minuten Fokus, 5 Minuten Pause) | `Fokus` auf dem roten Zettel |
| Wochenrückschau | `Σ` auf dem grünen Zettel |

Aufgaben mit einer Frist in höchstens zwei Tagen gelten automatisch als dringend. Aufgaben unter zwei Minuten landen immer bei „Sofort erledigen“.

## iPhone-Abgleich einrichten (optional)

Der Abgleich läuft über ein privates Microsoft-Konto und braucht eine eigene, kostenlose App-Registrierung:

1. Im [Microsoft Entra Admin Center](https://entra.microsoft.com) unter „App-Registrierungen“ eine App anlegen, die persönliche Microsoft-Konten zulässt.
2. Unter „Authentifizierung“ die Plattform „Mobilgerät- und Desktopanwendungen“ mit der Umleitungs-URI `http://localhost` hinzufügen.
3. Unter „API-Berechtigungen“ die delegierte Microsoft-Graph-Berechtigung `Tasks.ReadWrite` hinzufügen.
4. `py -m pip install msal` ausführen.
5. Die App beenden und in `%APPDATA%\EisenhowerNotes\config.json` die Anwendungs-ID (Client-ID) eintragen:

   ```json
   {
     "autostart": true,
     "todo_client_id": "DEINE-CLIENT-ID"
   }
   ```

6. Auf dem iPhone das Microsoft-Konto für Erinnerungen aktivieren und dort eine Liste namens `Sofort` anlegen.
7. Die App starten und im Browser anmelden.

Offene Einträge der Liste erscheinen unter „Sofort erledigen“. Abgehakt wird in beide Richtungen. **Löschst du eine solche Aufgabe am PC, wird sie in Microsoft To Do als erledigt markiert.** Am PC angelegte Aufgaben bleiben nur am PC.

## Daten

Alles liegt lokal und unverschlüsselt in `%APPDATA%\EisenhowerNotes`. Mit eingerichtetem Abgleich liegt dort auch `msal_cache.bin` mit deiner Microsoft-Anmeldung. **Diese Datei nie weitergeben.** Ohne Abgleich baut die App keine Internetverbindung auf.

Ist eine Aufgabendatei beschädigt, legt die App sie als `….defekt-<Datum>` im selben Ordner ab, meldet das und beginnt mit einer leeren Liste.

## Entfernen

App beenden (Task-Manager, `pythonw.exe`), dann `Eisenhower.pyw` und den Ordner `%APPDATA%\EisenhowerNotes` löschen. Den Autostart entfernt dieser PowerShell-Befehl:

```powershell
Remove-ItemProperty HKCU:\Software\Microsoft\Windows\CurrentVersion\Run -Name EisenhowerNotes
```

## Tests

```powershell
py test_eisenhower.py
```

## Lizenz

[MIT](LICENSE)
