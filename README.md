# 📈 LTspice to Excel

**Macht aus dem Textexport von LTspice ein fertig formatiertes Excel-Punktdiagramm – als Windows-Programm und als Webseite.**

In LTspice exportiert man Messkurven über *Rechtsklick → File → Export data as text*. Diese Textdatei zieht man in das Programm, wählt aus, welche Größen auf die Achsen sollen, und bekommt eine Excel-Datei mit sauberem Diagramm und vollständiger Wertetabelle: Achsen mit Formelzeichen und Einheit, sinnvolle Skalierung, Kennlinie nur als Punkte.

Es gibt zwei Fassungen mit denselben Funktionen:

- **Windows-Programm** (`windows/`): eine einzelne `.exe`, die vom USB-Stick läuft. Sie braucht nur Excel und das in Windows enthaltene .NET Framework 4.8.
- **Webseite** (`web/`): läuft komplett im Browser und erzeugt die `.xlsx` selbst. Excel braucht man nur zum Öffnen. Die Messdaten verlassen den Rechner nicht.

---

## ✨ Funktionen

- 📂 **Datei reinziehen** oder auswählen; LTspice-Exporte in ANSI, UTF-8 oder UTF-16 werden erkannt
- 🔀 **Alle Analysearten**: DC-Sweep, Transient, AC (Betrag in dB und Phase in ° getrennt), `.step`-Läufe als einzelne Kurven
- 🏷️ **Achsen automatisch**: Formelzeichen (`V(n001)` → `U(n001)`), Einheit mit Präfix (mA, µs, kHz …), Grenzen und Schritte mit 1/2/2,5/5, logarithmisch für Frequenzgänge
- 🎯 **Schlaue Vorauswahl**: Kollektor- bzw. Diodenstrom auf der Y-Achse; bei Dioden und LEDs wird automatisch auf den Durchlassbereich gezoomt
- 🖼️ **Live-Vorschau**, die dem späteren Excel-Diagramm entspricht
- ⚪ **Punktdichte**: dichte Sweeps gleichmäßig ausdünnen, damit die Punkte nicht zur Linie verschmelzen (die Tabelle behält alle Messwerte)
- 🧮 **Auswertung**:
  - Leistungshyperbel zu einem eingegebenen Pmax, in Excel als Formel
  - Schleusenspannung per Tangente, in Excel mit `INTERCEPT`/`SLOPE` nachvollziehbar
- 🏷️ **Legende** mit lesbaren Parametern (`I1=25µ` → `I1 = 25 µA`)
- 📑 **Aufgeräumte Excel-Datei**: Blatt „Diagramm“ mit dem Diagramm, Blatt „Daten“ mit allen Messwerten, Auswertung und ausgedünnten Punkten. Mehrere Dateien lassen sich so leicht in einer Mappe sammeln
- 🌙 **Helles und dunkles Design** zum Umschalten; das Diagramm bleibt immer hell wie in Excel
- 📱 **Als App installierbar** auf iPad, iPhone, Android, Windows und Mac, funktioniert danach auch offline

> ⚠️ **Auf Apple-Geräten nicht getestet:** Entwickelt und geprüft wurde unter Windows und Android. Auf iPad, iPhone und Mac (Safari) sollte alles funktionieren, ist aber nicht getestet. Rückmeldungen gern als Issue.

---

## 🚀 Schnellstart

**Windows:** [`windows/LTspice-to-Excel.exe`](windows/LTspice-to-Excel.exe) herunterladen und starten. Die `.exe` ist nicht signiert, deshalb kann Windows beim ersten Start warnen. Selbst bauen: [docs/Windows.md](docs/Windows.md).

**Webseite:** Den Ordner [`web/site`](web/site) mit einem beliebigen Webserver ausliefern, oder `index.html` lokal im Browser öffnen. Wie man die Seite mit Impressum auf einem eigenen Server veröffentlicht: [docs/Webseite.md](docs/Webseite.md).

Bedienung und Hinweise zu den Funktionen: [docs/Bedienung.md](docs/Bedienung.md).

---

## 🍴 Mitmachen und Weiterentwickeln

Du willst das Werkzeug anpassen oder verbessern? Dann **forke bitte dieses Repo**, statt den Code einzeln zu kopieren, und schreib kurz ein Issue, was du vorhast. So bleibt sichtbar, woher der Code stammt, und gute Verbesserungen können zurückfließen.

## 📄 Lizenz

[AGPL-3.0](LICENSE) © 2026 J4NN1KLA5

Kurz gesagt:
- Du darfst das Werkzeug frei nutzen, kopieren und verändern.
- Gibst du eine veränderte Fassung weiter oder bietest sie als Webseite an, muss sie ebenfalls unter der AGPL-3.0 stehen, mit vollständigem Quellcode und dem Urheberrechtshinweis.

Maßgeblich ist der Lizenztext in [LICENSE](LICENSE).

LTspice ist eine Marke von Analog Devices, Inc., Excel eine Marke der Microsoft Corporation. Dieses Projekt steht mit keinem der beiden Unternehmen in Verbindung.
