# Word COM で docx を PDF へ書き出す（COM 切断に強い作り）
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$Pdf
)
$full = (Resolve-Path $Path).Path
$pdfFull = [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Pdf))
if (Test-Path $pdfFull) { Remove-Item $pdfFull -Force }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $word.Documents.Open($full, $false, $true)   # 読み取り専用で開く
try {
    $doc.ExportAsFixedFormat($pdfFull, 17)
}
catch {
    Write-Output ("export error: " + $_.Exception.Message)
}
try { $doc.Close(0) } catch {}
try { $word.Quit() } catch {}
Start-Sleep -Seconds 2
if (Test-Path $pdfFull) {
    Write-Output ("ok: " + $pdfFull + " " + [math]::Round((Get-Item $pdfFull).Length / 1KB) + "KB")
}
else {
    Write-Output "pdf not created"
}
