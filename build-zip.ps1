$repoRoot = Split-Path -Parent $PSScriptRoot
$outZip = Join-Path $repoRoot 'sreenija-embroidery-works.zip'
if (Test-Path $outZip) { Remove-Item $outZip -Force }
Compress-Archive -Path (Join-Path $repoRoot '*') -DestinationPath $outZip
