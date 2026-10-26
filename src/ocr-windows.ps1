# OCR with the Windows built-in engine (Windows.Media.Ocr): local, no downloads, no network.
# Usage: powershell -NoProfile -File ocr-windows.ps1 <image> [<image> ...]
# Output: one JSON object per line: {"file":..., "text":..., "ms":...}. Needs an installed OCR language (English by default).
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]

$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
	$_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, [Type]$type) {
	$task = $asTask.MakeGenericMethod($type).Invoke($null, @($op))
	$task.Wait(-1) | Out-Null
	$task.Result
}

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if (-not $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new('en-US')) }
if (-not $engine) { [Console]::Error.WriteLine('No OCR engine available (install an OCR language pack).'); exit 3 }

foreach ($f in $Files) {
	$sw = [Diagnostics.Stopwatch]::StartNew()
	try {
		$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path $f).Path)) ([Windows.Storage.StorageFile])
		$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
		$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
		$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
		$result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
		$text = ($result.Lines | ForEach-Object { $_.Text }) -join "`n"
		$err = $null
	} catch { $text = ''; $err = $_.Exception.Message }
	[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
	[Console]::Out.WriteLine(([pscustomobject]@{ file = $f; text = $text; ms = $sw.ElapsedMilliseconds; error = $err } | ConvertTo-Json -Compress))
}
