# Veröffentlicht die Web-Version auf dem Tunnel-Pi (nginx, Port 8081, Ordner /var/www/kennlinie)
# Setzt dabei Name, Anschrift und E-Mail aus Impressum-Angaben.txt in Impressum und Datenschutzerklärung ein.
# Copyright (c) 2026 J4NN1KLA5
$ErrorActionPreference = 'Stop'
$hier = $PSScriptRoot
$pi = 'pi@DEIN_PI'

# Angaben lesen und prüfen
$werte = @{}
foreach ($z in Get-Content "$hier\Impressum-Angaben.txt" -Encoding UTF8) {
    if ($z -match '^\s*#' -or $z -notmatch ':') { continue }
    $k, $v = $z -split ':', 2
    $werte[$k.Trim()] = $v.Trim()
}
$felder = [ordered]@{ '{{NAME}}' = 'Name'; '{{STRASSE}}' = 'Straße und Hausnummer'; '{{PLZ_ORT}}' = 'PLZ und Ort'; '{{EMAIL}}' = 'E-Mail' }
foreach ($f in $felder.Values) { if (-not $werte[$f]) { throw "In Impressum-Angaben.txt fehlt: $f" } }
if ($werte['E-Mail'] -notmatch '^[^@\s<>"]+@[^@\s<>"]+\.[^@\s<>"]+$') { throw 'Die E-Mail-Adresse sieht ungültig aus.' }

# Seitenordner kopieren und Platzhalter ersetzen (HTML-sicher)
$bau = Join-Path $env:TEMP 'kennlinie-bau'
if (Test-Path $bau) { Remove-Item $bau -Recurse -Force }
Copy-Item "$hier\site" $bau -Recurse
foreach ($datei in 'impressum.html', 'datenschutz.html') {
    $p = Join-Path $bau $datei
    $t = [IO.File]::ReadAllText($p)
    foreach ($ph in $felder.Keys) { $t = $t.Replace($ph, [Net.WebUtility]::HtmlEncode($werte[$felder[$ph]])) }
    # freiwillige Zeile, z. B. "c/o Impressum-Service 12345"
    $zusatz = if ($werte['Adresszusatz']) { [Net.WebUtility]::HtmlEncode($werte['Adresszusatz']) + '<br>' } else { '' }
    $t = $t.Replace('{{ZUSATZ}}', $zusatz)
    [IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding $false))
}
if (Select-String -Path "$bau\*.html" -Pattern '\{\{' -Quiet) { throw 'Es sind noch Platzhalter übrig.' }
# Versionsnummer an CSS und Skripte hängen: Browser holen nach einem Update sicher die neuen, zusammenpassenden Dateien
$ver = Get-Date -Format 'yyyyMMddHHmm'
foreach ($p in Get-ChildItem "$bau\*.html") {
    $t = [IO.File]::ReadAllText($p.FullName)
    foreach ($n in 'style.css', 'theme.js', 'kern.js', 'app.js') { $t = $t.Replace("=""$n""", "=""$n`?v=$ver""") }
    [IO.File]::WriteAllText($p.FullName, $t, (New-Object Text.UTF8Encoding $false))
}

# Hochladen und austauschen
ssh -o BatchMode=yes $pi 'rm -rf /tmp/kennlinie-neu'
scp -q -r $bau "${pi}:/tmp/kennlinie-neu"
ssh -o BatchMode=yes $pi 'set -e; cd /var/www; sudo rm -rf kennlinie.neu kennlinie.alt; sudo cp -r /tmp/kennlinie-neu kennlinie.neu; sudo chown -R root:root kennlinie.neu; sudo chmod -R u=rwX,go=rX kennlinie.neu; if [ -d kennlinie ]; then sudo mv kennlinie kennlinie.alt; fi; sudo mv kennlinie.neu kennlinie; sudo rm -rf kennlinie.alt /tmp/kennlinie-neu; ls kennlinie'
Remove-Item $bau -Recurse -Force
'Veröffentlicht.'
