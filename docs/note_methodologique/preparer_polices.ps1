# Copie Aptos du cache de Microsoft 365 vers polices/ (hors git : police non redistribuable).
# Si un fichier manque : choisir Aptos, Aptos Display et Aptos Mono une fois dans Word, puis relancer.
Add-Type -AssemblyName PresentationCore
$en = [Globalization.CultureInfo]'en-US'
$cache = Join-Path $env:LOCALAPPDATA 'Microsoft\FontCache\4\CloudFonts'
$cible = Join-Path $PSScriptRoot 'polices'
New-Item -ItemType Directory -Force $cible | Out-Null
foreach ($famille in 'Aptos', 'Aptos Display', 'Aptos Mono') {
    foreach ($f in Get-ChildItem -LiteralPath (Join-Path $cache $famille) -Filter *.ttf) {
        $g = New-Object System.Windows.Media.GlyphTypeface -ArgumentList ([Uri]$f.FullName)
        $style = $g.Win32FaceNames[$en] -replace ' ', ''
        $nom = ($famille -replace ' ', '') + "-$style.ttf"
        Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $cible $nom) -Force
        $nom
    }
}
