# 🧭 Bedienung

## 1. Export aus LTspice

Im Plot-Fenster mit Rechtsklick → *File* → *Export data as text* die gewünschten Kurven als Textdatei speichern. Bei `.step`-Analysen enthält die Datei alle Läufe.

## 2. Datei laden

Datei in das Fenster ziehen oder auf das Feld oben links klicken. Angezeigt werden Analyseart, Anzahl der Werte und die Zahl der Kurven.

## 3. Werte wählen

- **X-Achse:** eine Größe, normalerweise die erste Spalte (Spannung, Zeit oder Frequenz).
- **Y-Achse:** eine oder mehrere Größen. Vorausgewählt ist der Kollektor- bzw. Diodenstrom, sonst die erste veränderliche Größe mit anderer Einheit als x.

## 4. Diagramm

- Titel, Achsbeschriftung, Einheit (Präfix), Minimum, Maximum und Hauptschritt lassen sich frei ändern.
- **Automatisch** stellt eine Achse wieder auf den Vorschlag zurück.
- Frequenzgänge bekommen automatisch eine logarithmische Frequenzachse.
- Bei Dioden und LEDs zeigt das Programm von selbst nur den Durchlassbereich ab 0 V.

## 5. Darstellung

- **Punktgröße** 2 bis 8.
- **Punktdichte:** LTspice liefert oft über 1000 Punkte pro Kurve, die im Diagramm zu einer Linie verschmelzen. Ausgedünnt werden die Punkte gleichmäßig entlang der Kennlinie verteilt, auch im steilen Teil. Die ausgedünnten Punkte stehen im Blatt „Daten“ rechts neben der Tabelle, die weiterhin alle Messwerte enthält.
- Feines Hilfsgitter und Legende lassen sich an- und abschalten.

## 6. Auswertung

- **Pmax:** zeichnet die Leistungshyperbel I = Pmax / U ein, nur bei einer einzelnen Kennlinie I über U. In Excel steht Pmax in einer Zelle, die Hyperbel ist als Formel darauf bezogen. Ist Pmax eingetragen, zoomt das Programm bei Dioden so, dass der Schnittpunkt etwa in der Mitte liegt.
- **Schleusenspannung:** nur bei einer einzelnen Kennlinie I über U. Ausgleichsgerade durch den oberen Teil der sichtbaren Kennlinie, also alle Punkte ab 50 % des sichtbaren Maximalstroms. U_S ist ihr Schnittpunkt mit der U-Achse. Das Ergebnis hängt vom Strombereich ab: Ein kleinerer Y-Bereich ergibt eine kleinere U_S.

## 7. Excel-Datei

Die Datei hat zwei Blätter:

- **Diagramm:** nur das Diagramm.
- **Daten:** links alle Messwerte, daneben Pmax mit der Leistungshyperbel und die Tangente samt U_S, rechts die ausgedünnten Punkte. Pmax steht in einer eigenen Zelle; ändert man sie, rechnet Excel die Hyperbel neu.

**Mehrere Diagramme in einer Datei sammeln:** Beide Dateien öffnen, in der einen die Blätter „Diagramm“ und „Daten“ mit Strg+Klick markieren, Rechtsklick → *Verschieben oder kopieren* → die andere Datei wählen und *Kopie erstellen* anhaken. Excel nennt die Blätter dann z. B. „Diagramm (2)“ und „Daten (2)“ und passt die Bezüge an. Nur das Diagramm allein zu kopieren reicht nicht, es würde weiter auf die alte Datei zeigen.

Gespeichert wird so:

- Windows-Programm: Die Datei wird neben der Textdatei gespeichert und auf Wunsch gleich geöffnet.
- Webseite: Die Datei landet im Download-Ordner. Auf iPad und iPhone öffnet sich stattdessen das Teilen-Menü: „In Dateien sichern“ oder direkt in Excel öffnen.

## 8. Hell und dunkel

Oben rechts schaltet ein Regler zwischen hellem und dunklem Design um. Ohne eigene Wahl richtet sich das Design nach der Einstellung des Geräts. Die Vorschau bleibt immer hell, so wie das Diagramm später in Excel.

## 9. Als App installieren (Tablet, Handy, PC, Mac)

Die Webseite lässt sich wie eine App installieren. Sie bekommt dann ein eigenes Symbol, öffnet sich ohne Adressleiste und funktioniert nach dem ersten Start auch **ohne Internet**.

| Gerät | So geht's |
|---|---|
| iPad / iPhone | In Safari (ab iOS 16.4 auch Chrome, Edge, Firefox) auf **Teilen** tippen → **„Zum Home-Bildschirm“** |
| Android | Chrome, Edge oder Samsung Internet: Knopf **„Als App installieren“** oben rechts, oder Menü ⋮ → **„App installieren“** |
| Windows, Linux, ChromeOS | Chrome oder Edge: Knopf **„Als App installieren“** oder das Installieren-Symbol in der Adressleiste |
| Mac | Safari (ab macOS 14): **Ablage → „Zum Dock hinzufügen“**; Chrome/Edge wie unter Windows |
| Firefox am PC/Mac | kein Installieren möglich, die Webseite funktioniert aber normal |

> ⚠️ Auf iPad, iPhone und Mac ist das nicht getestet, auch nicht das Speichern über das Teilen-Menü.

Gespeichert werden dabei nur die Programmdateien der Seite, nie Messdaten. Updates kommen automatisch, sobald das Gerät online ist.

Alle Ergebnisse ohne Gewähr – bitte vor der Verwendung selbst prüfen.
