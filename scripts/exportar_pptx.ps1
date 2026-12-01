# exportar_pptx.ps1 — exporta cada diapositiva de un PPT a PNG con PowerPoint (COM). Lo llama build.py.
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/exportar_pptx.ps1 -Origen <archivo.pptx> -Destino <carpeta>
# Escribe en -Destino: NN.png (1920 px de ancho, una por diapositiva, en orden) y diapositivas.json con, por
# diapositiva: n, oculta y los textos (top, left, tamaño de letra, tipo de marcador) para que build.py elija el título.
# Abre el PPT en solo lectura y sin ventana; no lo modifica.
param(
  [Parameter(Mandatory = $true)][string]$Origen,
  [Parameter(Mandatory = $true)][string]$Destino,
  [int]$Ancho = 1920
)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Destino | Out-Null
$pp = $null; $pres = $null
try {
  $pp = New-Object -ComObject PowerPoint.Application
  $pres = $pp.Presentations.Open((Resolve-Path $Origen).Path, -1, 0, 0)   # solo lectura, sin ventana
  $alto = [int]($Ancho * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth)
  $salida = @()
  foreach ($s in $pres.Slides) {
    $n = '{0:D2}' -f $s.SlideIndex
    $oculta = [bool]($s.SlideShowTransition.Hidden -ne 0)
    if (-not $oculta) { $s.Export((Join-Path $Destino "$n.png"), 'PNG', $Ancho, $alto) }
    $textos = @()
    foreach ($sh in $s.Shapes) {
      if ($sh.HasTextFrame -and $sh.TextFrame.HasText) {
        $ph = -1
        try { $ph = [int]$sh.PlaceholderFormat.Type } catch { }
        $textos += [pscustomobject]@{ top = [double]$sh.Top; left = [double]$sh.Left; size = [double]$sh.TextFrame.TextRange.Font.Size; ph = $ph; texto = [string]$sh.TextFrame.TextRange.Text }
      }
    }
    $salida += [pscustomobject]@{ n = $s.SlideIndex; archivo = "$n.png"; oculta = $oculta; textos = $textos }
  }
  $json = ConvertTo-Json -InputObject @($salida) -Depth 5
  [System.IO.File]::WriteAllText((Join-Path $Destino 'diapositivas.json'), $json, (New-Object System.Text.UTF8Encoding($false)))
  Write-Output "OK $($pres.Slides.Count)"
} catch {
  [Console]::Error.WriteLine("ERROR: " + ($_.Exception.Message -replace '\s+', ' '))
  exit 1
} finally {
  if ($pres) { $pres.Close() }
  if ($pp) { $pp.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null }
}
