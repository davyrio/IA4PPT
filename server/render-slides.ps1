# Rendu des diapositives d'un PPTX en PNG, par PowerPoint (automatisation COM, poste Windows).
# Le fichier est ouvert en lecture seule, sans fenêtre ; PowerPoint n'est jamais fermé
# (il peut contenir les présentations de l'utilisateur).
# Usage : powershell -File render-slides.ps1 <fichier.pptx> <dossier de sortie> [largeur]
param([string]$Source, [string]$Out, [int]$Width = 960)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$app = New-Object -ComObject PowerPoint.Application
# Open(FileName, ReadOnly, Untitled, WithWindow)
$pres = $app.Presentations.Open($Source, -1, 0, 0)
try {
  $n = $pres.Slides.Count
  $h = [int]($Width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth)
  "total $n"
  for ($i = 1; $i -le $n; $i++) {
    $file = Join-Path $Out ('s{0:D3}.png' -f $i)
    $pres.Slides.Item($i).Export($file, 'PNG', $Width, $h)
    "done $i"
  }
} finally {
  $pres.Close()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
}
