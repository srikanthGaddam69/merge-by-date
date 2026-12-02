<#
.SYNOPSIS
  Merge images and PDFs into ONE PDF, ordered by date.

.DESCRIPTION
  Accepts any mix of files and folders (jpg, png, bmp, gif, tif, pdf). Each document is
  given a date and the documents are sorted oldest -> newest and written to a single
  A4 PDF (every PDF page and every image becomes one page).

  Date is detected, in order, from:
    1. A date in the file name (2026-11-30, 20261130, 30-11-2026, 30.11.2026)
    2. Dates printed in the document, read with Windows OCR (only with -Ocr;
       the first plausible date, 2000 or later and not in the future, is used)
    3. EXIF capture date (photos)
    4. File last-modified time

  Windows only: needs Windows PowerShell 5.1 (powershell.exe), no extra installs.

.PARAMETER Path       Files and/or folders (folders are searched recursively).
.PARAMETER Output     Output PDF path. Default: merged.pdf
.PARAMETER SortBy     Auto (default, by detected date) | Name | Modified | Given (keep input order)
.PARAMETER Ocr        Read dates from the document contents with Windows OCR.
.PARAMETER Descending Newest first.
.PARAMETER ListOnly   Show detected dates and order, do not create the PDF.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\Merge-ByDate.ps1 .\scans -Ocr -Output records.pdf
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory, Position = 0)][string[]]$Path,
  [string]$Output = 'merged.pdf',
  [ValidateSet('Auto', 'Name', 'Modified', 'Given')][string]$SortBy = 'Auto',
  [switch]$Ocr,
  [switch]$Descending,
  [switch]$ListOnly
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Run with Windows PowerShell 5.1: powershell.exe -File Merge-ByDate.ps1 ...' }

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.DataWriter, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrResult, Windows.Media.Ocr, ContentType = WindowsRuntime]

$asTaskOp = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asTaskAct = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Await($op, $type) { $t = $asTaskOp.MakeGenericMethod($type).Invoke($null, @($op)); $t.Wait(); $t.Result }
function AwaitAction($op) { $t = $asTaskAct.Invoke($null, @($op)); $t.Wait() }

$maxDim = 2480   # ~A4 @ 300 dpi
$imageExt = '.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tif', '.tiff'
$wordExt = '.docx', '.doc', '.docm', '.rtf', '.odt'
$textExt = '.txt'
$ocrEngine = $null
if ($Ocr) {
  $ocrEngine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
  if (-not $ocrEngine) { Write-Warning 'No OCR language available; -Ocr ignored.'; $Ocr = $false }
}

function Get-OcrText([byte[]]$png) {
  $ms = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
  $w = New-Object Windows.Storage.Streams.DataWriter($ms)
  $w.WriteBytes($png)
  $null = Await ($w.StoreAsync()) ([uint32])
  $ms.Seek(0)
  $dec = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ms)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $bmp = Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
  (Await ($ocrEngine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])).Text
}

$months = @{ JAN = 1; FEB = 2; MAR = 3; APR = 4; MAY = 5; JUN = 6; JUL = 7; AUG = 8; SEP = 9; OCT = 10; NOV = 11; DEC = 12 }
function New-Date($y, $m, $d) {
  $y = [int]$y; if ($y -lt 100) { $y += 2000 }
  try { $dt = New-Object DateTime($y, [int]$m, [int]$d) } catch { return $null }
  if ($y -ge 2000 -and $dt -le (Get-Date)) { $dt } else { $null }
}
function Find-Dates([string]$text) {
  $r = @()
  foreach ($m in [regex]::Matches($text, '(?<!\d)(20\d\d)[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)')) { $r += [pscustomobject]@{ I = $m.Index; D = (New-Date $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value) } }
  foreach ($m in [regex]::Matches($text, '(?<!\d)(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?!\d)')) { $r += [pscustomobject]@{ I = $m.Index; D = (New-Date $m.Groups[3].Value $m.Groups[2].Value $m.Groups[1].Value) } }
  foreach ($m in [regex]::Matches($text, '(?<!\d)(\d{1,2})[\s-]?([A-Za-z]{3})[A-Za-z]*[\s-]?(\d{4}|\d{2})(?!\d)')) {
    $mo = $months[$m.Groups[2].Value.ToUpper()]; if ($mo) { $r += [pscustomobject]@{ I = $m.Index; D = (New-Date $m.Groups[3].Value $mo $m.Groups[1].Value) } }
  }
  foreach ($m in [regex]::Matches($text,   '(?<!\d)(20\d\d)(\d\d)(\d\d)(?!\d)')) { $r += [pscustomobject]@{ I = $m.Index; D = (New-Date $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value) } }
    $r | Where-Object { $_.D } | Sort-Object I | ForEach-Object { $_.D }
}

# Encode a bitmap as a JPEG page, scaled down to $maxDim
function ConvertTo-Page([Drawing.Image]$img) {
  $s = [Math]::Min(1.0, $maxDim / [Math]::Max($img.Width, $img.Height))
  $w = [int]($img.Width * $s); $h = [int]($img.Height * $s)
  $bmp = New-Object Drawing.Bitmap($w, $h)
  $g = [Drawing.Graphics]::FromImage($bmp)
  $g.Clear([Drawing.Color]::White); $g.InterpolationMode = 'HighQualityBicubic'
  $g.DrawImage($img, 0, 0, $w, $h); $g.Dispose()
  $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
  $ep = New-Object Drawing.Imaging.EncoderParameters(1)
  $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]85)
  $jm = New-Object IO.MemoryStream
  $bmp.Save($jm, $codec, $ep)
  $png = $null
  if ($Ocr) { $pm = New-Object IO.MemoryStream; $bmp.Save($pm, [Drawing.Imaging.ImageFormat]::Png); $png = $pm.ToArray() }
  $bmp.Dispose()
  [pscustomobject]@{ Jpeg = $jm.ToArray(); W = $w; H = $h; Png = $png }
}

function Get-ExifDate([Drawing.Image]$img) {
  foreach ($id in 0x9003, 0x9004, 0x0132) {
    $p = $img.PropertyItems | Where-Object { $_.Id -eq $id } | Select-Object -First 1
    if ($p) {
      $s = [Text.Encoding]::ASCII.GetString($p.Value).Trim([char]0, ' ')
      $d = [DateTime]::MinValue
      if ([DateTime]::TryParseExact($s, 'yyyy:MM:dd HH:mm:ss', $null, 'None', [ref]$d)) { return $d }
    }
  }
}

# ---- collect input files ----
$files = @()
foreach ($p in $Path) {
  if (-not (Test-Path -LiteralPath $p)) { Write-Warning "Not found: $p"; continue }
  $item = Get-Item -LiteralPath $p
  if ($item.PSIsContainer) { $files += Get-ChildItem -LiteralPath $p -File -Recurse | Sort-Object FullName } else { $files += $item }
}
$outFull = [IO.Path]::GetFullPath($(if ([IO.Path]::IsPathRooted($Output)) { $Output } else { Join-Path (Get-Location).Path $Output }))
$files = @($files | Where-Object { ($imageExt + '.pdf' + $wordExt + $textExt) -contains $_.Extension.ToLower() -and $_.FullName -ne $outFull })
if (-not $files) { throw 'No supported files (images, PDFs, Word documents, text) found.' }
$word = $null
$tmpDir = Join-Path ([IO.Path]::GetTempPath()) ('mbd_' + [guid]::NewGuid().ToString('N'))

# Convert a Word/RTF/text file to a temporary PDF with Microsoft Word; returns pdf path and the document text
function ConvertFrom-Word([string]$file) {
  if (-not $script:word) {
    try { $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $false; $script:word.DisplayAlerts = 0 }
    catch { throw 'Microsoft Word is required for Word/RTF/text files. Convert them to PDF first, or use the web version.' }
    $null = New-Item -ItemType Directory -Path $tmpDir -Force
  }
  $doc = $script:word.Documents.Open($file, [ref]$false, [ref]$true)   # read-only
  try {
    [string]$pdfPath = Join-Path $tmpDir ([guid]::NewGuid().ToString('N') + '.pdf')
    $doc.SaveAs2([ref]$pdfPath, [ref]17)   # wdFormatPDF; ExportAsFixedFormat can hang when Word is automated
    [pscustomobject]@{ Pdf = $pdfPath; Text = $doc.Content.Text }
  } finally { $doc.Close([ref]$false) }
}

# ---- build documents: pages + date ----
$docs = @(); $seq = 0
foreach ($f in $files) {
  $pages = @(); $exif = $null; $docText = ''
  $ext = $f.Extension.ToLower(); $pdfFile = $f.FullName
  if (($wordExt + $textExt) -contains $ext) {
    $conv = ConvertFrom-Word $f.FullName; $pdfFile = $conv.Pdf; $docText = $conv.Text; $ext = '.pdf'
  }
  if ($ext -eq '.pdf') {
    $sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfFile)) ([Windows.Storage.StorageFile])
    $pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
    for ($i = 0; $i -lt $pdf.PageCount; $i++) {
      $pg = $pdf.GetPage($i)
      $sc = $maxDim / [Math]::Max($pg.Size.Width, $pg.Size.Height)
      $o = New-Object Windows.Data.Pdf.PdfPageRenderOptions
      $o.DestinationWidth = [uint32]($pg.Size.Width * $sc); $o.DestinationHeight = [uint32]($pg.Size.Height * $sc)
      $st = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      AwaitAction ($pg.RenderToStreamAsync($st, $o))
      $b = New-Object byte[] $st.Size; $st.Seek(0)
      $rd = New-Object Windows.Storage.Streams.DataReader($st)
      $null = Await ($rd.LoadAsync([uint32]$st.Size)) ([uint32]); $rd.ReadBytes($b)
      $img = [Drawing.Image]::FromStream((New-Object IO.MemoryStream(, $b)))
      $pages += ConvertTo-Page $img; $img.Dispose(); $pg.Dispose()
    }
  } else {
    $img = [Drawing.Image]::FromFile($f.FullName)
    $exif = Get-ExifDate $img
    $op = $img.PropertyItems | Where-Object { $_.Id -eq 0x112 } | Select-Object -First 1
    if ($op) {
      switch ($op.Value[0]) { 3 { $img.RotateFlip('Rotate180FlipNone') } 6 { $img.RotateFlip('Rotate90FlipNone') } 8 { $img.RotateFlip('Rotate270FlipNone') } }
    }
    $pages += ConvertTo-Page $img; $img.Dispose()
  }

  $date = $null; $src = ''
  $nd = Find-Dates $f.BaseName | Select-Object -First 1
  if ($nd) { $date = $nd; $src = 'filename' }
  if (-not $date -and $docText) {
    $td = Find-Dates $docText | Select-Object -First 1
    if ($td) { $date = $td; $src = 'text' }
  }
  if (-not $date -and $Ocr) {
    $txt = ($pages | Where-Object { $_.Png } | ForEach-Object { Get-OcrText $_.Png }) -join "`n"
    $od = Find-Dates $txt | Select-Object -First 1
    if ($od) { $date = $od; $src = 'ocr' }
  }
  if (-not $date -and $exif) { $date = $exif; $src = 'exif' }
  if (-not $date) { $date = $f.LastWriteTime; $src = 'modified' }
  $seq++
  $docs += [pscustomobject]@{ Seq = $seq; File = $f.Name; Date = $date; Source = $src; Modified = $f.LastWriteTime; Pages = $pages }
}
if ($word) { $word.Quit([ref]$false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
if (Test-Path $tmpDir) { Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue }

switch ($SortBy) {
  'Auto'     { $docs = $docs | Sort-Object Date, Seq -Descending:$Descending }
  'Name'     { $docs = $docs | Sort-Object File, Seq -Descending:$Descending }
  'Modified' { $docs = $docs | Sort-Object Modified, Seq -Descending:$Descending }
  'Given'    { }
}
$n = 0
$docs | ForEach-Object { $n++; '{0,3}. {1:yyyy-MM-dd}  ({2,-8})  {3}  [{4} page(s)]' -f $n, $_.Date, $_.Source, $_.File, $_.Pages.Count }
if ($ListOnly) { return }

# ---- write PDF ----
$all = @($docs | ForEach-Object { $_.Pages })
$W = 595; $H = 842; $m = 20
$ms = New-Object IO.MemoryStream
$enc = [Text.Encoding]::GetEncoding('iso-8859-1')
$offsets = @{}
function Put($s) { $b = $enc.GetBytes($s); $ms.Write($b, 0, $b.Length) }
function Obj($i) { $offsets[$i] = $ms.Position; Put "$i 0 obj`n" }
Put "%PDF-1.4`n"
$cnt = $all.Count
Obj 1; Put "<< /Type /Catalog /Pages 2 0 R >>`nendobj`n"
$kids = (0..($cnt - 1) | ForEach-Object { '{0} 0 R' -f (3 + 3 * $_) }) -join ' '
Obj 2; Put "<< /Type /Pages /Kids [$kids] /Count $cnt >>`nendobj`n"
$inv = [Globalization.CultureInfo]::InvariantCulture
for ($i = 0; $i -lt $cnt; $i++) {
  $pg = $all[$i]
  $s = [Math]::Min(($W - 2 * $m) / $pg.W, ($H - 2 * $m) / $pg.H)
  $dw = [Math]::Round($pg.W * $s, 2); $dh = [Math]::Round($pg.H * $s, 2)
  $x = [Math]::Round(($W - $dw) / 2, 2); $y = [Math]::Round(($H - $dh) / 2, 2)
  $po = 3 + 3 * $i
  Obj $po; Put ("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 $W $H] /Resources << /XObject << /Im0 {0} 0 R >> >> /Contents {1} 0 R >>`nendobj`n" -f ($po + 2), ($po + 1))
  $c = [string]::Format($inv, 'q {0} 0 0 {1} {2} {3} cm /Im0 Do Q', $dw, $dh, $x, $y)
  Obj ($po + 1); Put "<< /Length $($c.Length) >>`nstream`n$c`nendstream`nendobj`n"
  Obj ($po + 2); Put "<< /Type /XObject /Subtype /Image /Width $($pg.W) /Height $($pg.H) /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length $($pg.Jpeg.Length) >>`nstream`n"
  $ms.Write($pg.Jpeg, 0, $pg.Jpeg.Length); Put "`nendstream`nendobj`n"
}
$xref = $ms.Position; $total = 3 + 3 * $cnt
Put "xref`n0 $total`n0000000000 65535 f `n"
for ($k = 1; $k -lt $total; $k++) { Put ('{0:D10} 00000 n `n' -f $offsets[$k]) }
Put "trailer`n<< /Size $total /Root 1 0 R >>`nstartxref`n$xref`n%%EOF"
[IO.File]::WriteAllBytes($outFull, $ms.ToArray())
Write-Host "Wrote $outFull ($cnt pages)"






