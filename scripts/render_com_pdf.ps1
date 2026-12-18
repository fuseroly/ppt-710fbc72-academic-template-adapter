param(
  [Parameter(Mandatory=$true)][string]$InputPath,
  [Parameter(Mandatory=$true)][string]$PdfPath
)
$ErrorActionPreference = 'Stop'
$in = [System.IO.Path]::GetFullPath($InputPath)
$pdf = [System.IO.Path]::GetFullPath($PdfPath)
New-Item -ItemType Directory -Path ([System.IO.Path]::GetDirectoryName($pdf)) -Force | Out-Null
if (Test-Path -LiteralPath $pdf) { Remove-Item -LiteralPath $pdf -Force }
$app = $null
$pres = $null
try {
  $app = New-Object -ComObject PowerPoint.Application
  Write-Output ("RENDERER_VERSION=" + $app.Version)
  # ReadOnly=-1, Untitled=0, WithWindow=0: no interactive document window.
  $pres = $app.Presentations.Open($in, -1, 0, 0)
  $count = $pres.Slides.Count
  $pres.SaveAs($pdf, 32)  # ppSaveAsPDF
  Write-Output ("EXPORTED_PDF slides={0}" -f $count)
} finally {
  if ($pres) { try { $pres.Close() } catch {} }
  if ($app) { try { $app.Quit() } catch {} }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
