# 🌐 Webseite

Der Ordner `web/site` ist eine statische Webseite ohne Server-Code. Alles läuft im Browser:

| Datei | Inhalt |
|---|---|
| `kern.js` | Einlesen, Achsen, Auswertung und das Erzeugen der `.xlsx` mit Diagramm |
| `app.js` | Bedienung und Vorschau |
| `index.html`, `style.css`, `icon.svg` | Oberfläche |
| `theme.js` | Helles oder dunkles Design; die eigene Wahl steht im lokalen Speicher des Browsers (`theme`) |
| `manifest.json`, `sw.js`, `*.png` | Installierbare App (PWA): Name, Icons und Offline-Speicher. `sw.js` wird nur in der installierten App registriert, die normale Webseite speichert nichts im Browser |
| `impressum.html`, `datenschutz.html`, `haftung.html` | Rechtstexte mit Platzhaltern |

Die Excel-Datei wird ohne Bibliothek direkt im Browser zusammengesetzt: Tabellenblätter, Formeln und das Diagramm als DrawingML, verpackt als ZIP. `kern.js` läuft auch unter Node.js, damit man ihn ohne Browser testen kann.

## Lokal ausprobieren

`web/site/index.html` im Browser öffnen. Für den normalen Gebrauch reicht das.

## Öffentlich bereitstellen

Wer die Seite in Deutschland öffentlich anbietet, braucht ein Impressum und eine Datenschutzerklärung. Beides liegt mit Platzhaltern bei (`{{NAME}}`, `{{STRASSE}}`, `{{PLZ_ORT}}`, `{{EMAIL}}` und die freiwillige Zeile `{{ZUSATZ}}`, z. B. für die c/o-Anschrift eines Impressum-Service). Die Datenschutzerklärung geht davon aus, dass die Seite über Cloudflare ausgeliefert wird und der Server keine Zugriffsprotokolle schreibt. Bei anderem Hosting muss sie angepasst werden. Die E-Mail-Adresse steht zwischen `<!--email_off-->` und `<!--/email_off-->`, damit Cloudflare sie nicht per Skript verschleiert: Ein Impressum muss sie direkt lesbar zeigen.

1. `web/Impressum-Angaben.beispiel.txt` als `web/Impressum-Angaben.txt` speichern und ausfüllen. Diese Datei ist per `.gitignore` ausgeschlossen.
2. Den Server einrichten, zum Beispiel einen Raspberry Pi mit nginx:
   - `web/nginx/kennlinie.conf` nach `/etc/nginx/sites-available/kennlinie` kopieren.
   - Die Seite nach `sites-enabled` verlinken, `/var/www/kennlinie` anlegen und nginx neu laden.
   - Die Seite hört nur auf `127.0.0.1:8081`, schreibt keine Zugriffsprotokolle und erlaubt per CSP keine fremden Inhalte.
   - Die Seite selbst darf per CSP nichts senden (`connect-src 'none'`). Nur `sw.js` bekommt `connect-src 'self'`, damit der Offline-Speicher der App die eigenen Dateien laden kann.
   - Die Installierbarkeit als App braucht HTTPS. Über den Cloudflare-Tunnel ist das gegeben.
3. In `web/veroeffentlichen.ps1` bei `$pi` das SSH-Ziel eintragen (Schlüssel-Login, `sudo` ohne Passwort).
4. Das Skript ausführen. Es setzt die Angaben ein, prüft, dass keine Platzhalter übrig sind, und kopiert alles per `scp` nach `/var/www/kennlinie`.
5. Von außen erreichbar machen, zum Beispiel mit einer Public Hostname im Cloudflare-Tunnel: Service `HTTP`, URL `localhost:8081`.

Die Rechtstexte sind eine sorgfältige Vorlage, aber keine Rechtsberatung.
