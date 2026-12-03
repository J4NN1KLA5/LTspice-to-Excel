# 🪟 Windows-Programm

## Benutzen

`windows/LTspice-to-Excel.exe` ist eine einzelne Datei ohne Installation. Man kann sie zum Beispiel auf einen USB-Stick kopieren.

Voraussetzungen:
- Windows 10 oder 11 mit .NET Framework 4.8 (ist dort immer enthalten)
- Microsoft Excel (das Programm steuert Excel im Hintergrund)

Die Excel-Datei wird neben der Textdatei gespeichert und nie überschrieben. Gibt es den Namen schon, wird „(2)“, „(3)“ … angehängt.

Das Programm merkt sich nur die Wahl zwischen hellem und dunklem Design, in der Registry unter `HKEY_CURRENT_USER\Software\J4NN1KLA5\LTspiceToExcel` (Wert `Theme`). Ohne eigene Wahl folgt es der Windows-Einstellung.

Die `.exe` ist nicht signiert. Beim ersten Start kann deshalb SmartScreen warnen („Der Computer wurde durch Windows geschützt“). Auf verwalteten Rechnern (Schule, Firma) kann das Starten unbekannter Programme gesperrt sein. Dort ist die [Webseite](Webseite.md) die bessere Wahl.

## Selbst bauen

Es wird nichts installiert. Gebaut wird mit dem C#-Compiler, der in Windows enthalten ist:

```
windows\src\bauen.cmd
```

Das Skript erzeugt `windows\LTspice-to-Excel.exe`. Fehlt `app.ico`, erstellt `icon-erzeugen.ps1` das Icon neu.

Hinweise zum Code:
- Der Code ist C# 5, weil der mitgelieferte `csc.exe` keine neueren Sprachversionen kann.
- Die Oberfläche ist WPF, die XAML-Datei steckt als Ressource in der `.exe`.
- Excel wird über COM ohne feste Verweise angesprochen (`dynamic`). Zahlenformate werden dabei immer über `NumberFormatLocal` gesetzt, weil Excel `NumberFormat` über COM in der Landesschreibweise deutet.
