param(
  [Parameter(Mandatory=$true)][string]$Path,
  [switch]$Lines
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and
  $_.GetParameters().Count -eq 1 -and
  $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($WinRtTask, $ResultType) {
  $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
  $netTask = $asTask.Invoke($null, @($WinRtTask))
  $netTask.Wait(-1) | Out-Null
  $netTask.Result
}
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime] | Out-Null

$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if (-not $engine) {
  $lang = [Windows.Globalization.Language]::new('en-US')
  $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
}
if (-not $engine) {
  Write-Output ''
  exit 0
}
$result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])

if ($Lines) {
  # Uma entrada por linha reconhecida, com a caixa delimitadora (em pixels da
  # imagem). Assim o programa le a lista inteira numa chamada so e ainda sabe
  # onde clicar em cada linha.
  $lista = @()
  foreach ($linha in $result.Lines) {
    $x1 = [double]::MaxValue
    $y1 = [double]::MaxValue
    $x2 = 0.0
    $y2 = 0.0
    $texto = @()
    foreach ($p in $linha.Words) {
      $r = $p.BoundingRect
      if ($r.X -lt $x1) { $x1 = $r.X }
      if ($r.Y -lt $y1) { $y1 = $r.Y }
      if (($r.X + $r.Width) -gt $x2) { $x2 = $r.X + $r.Width }
      if (($r.Y + $r.Height) -gt $y2) { $y2 = $r.Y + $r.Height }
      $texto += $p.Text
    }
    if ($texto.Count -eq 0) { continue }
    $lista += [pscustomobject]@{
      texto = ($texto -join ' ')
      x = [int]$x1
      y = [int]$y1
      w = [int]($x2 - $x1)
      h = [int]($y2 - $y1)
    }
  }
  $json = ConvertTo-Json -InputObject $lista -Compress -Depth 4
  Set-Content -Path ($Path + ".ocr.json") -Value $json -Encoding utf8
  Write-Output $json
  exit 0
}

$out = $Path + ".ocr.txt"
Set-Content -Path $out -Value $result.Text -Encoding utf8
Write-Output $result.Text
