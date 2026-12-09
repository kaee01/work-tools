# make-xml.ps1
# コンソールログから <config>...</config> だけを切り出して
# unit2-config.xml を作る。Windows PowerShell 5.1 / PowerShell 7 両対応。
# 使い方: ログファイルを make-xml.bat にドラッグ&ドロップする
#         (引数なしで実行した場合はパス入力を求める)
param(
    [string]$LogPath
)

if ([string]::IsNullOrEmpty($LogPath)) {
    $LogPath = Read-Host 'ログファイルのパスを入力してください'
}
if (-not (Test-Path $LogPath)) {
    Write-Host "ファイルが見つかりません: $LogPath" -ForegroundColor Red
    exit 1
}

# 読み込み (UTF-8 で試し、失敗したら既定のエンコーディングで読む)
$bytes = [System.IO.File]::ReadAllBytes($LogPath)
try {
    $utf8 = New-Object System.Text.UTF8Encoding($false, $true)
    $text = $utf8.GetString($bytes)
} catch {
    $text = [System.Text.Encoding]::Default.GetString($bytes)
}
$lines = $text -split "`r`n|`r|`n"

# <config で始まる行を探す
$start = -1
for ($i = 0; $i -lt $lines.Count; $i++) {
    if ($lines[$i].TrimStart() -match '^<config[\s>]') { $start = $i; break }
}
if ($start -lt 0) {
    Write-Host 'NG: <config> の開始行が見つかりません' -ForegroundColor Red
    exit 1
}

# </config> を含む行を探す
$end = -1
for ($i = $start; $i -lt $lines.Count; $i++) {
    if ($lines[$i] -match '</config>') { $end = $i; break }
}
if ($end -lt 0) {
    Write-Host 'NG: </config> が見つかりません (ログが途中で切れている可能性があります)' -ForegroundColor Red
    exit 1
}

# 切り出し (--More-- の行は除く)
$out = New-Object System.Collections.ArrayList
for ($i = $start; $i -le $end; $i++) {
    if ($lines[$i] -match '--More--') { continue }
    [void]$out.Add($lines[$i])
}
$xmlText = ($out -join "`r`n")

# XML として読み込めるか検証 (失敗したらファイルは作らない)
try {
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlText)
} catch {
    Write-Host "NG: XMLとして読み込めません: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# 保存 (BOMなし UTF-8、ログと同じフォルダに unit2-config.xml)
$outPath = Join-Path (Split-Path $LogPath -Parent) 'unit2-config.xml'
$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outPath, $xmlText + "`r`n", $enc)

Write-Host "OK: $outPath を作成しました ($($out.Count) 行)" -ForegroundColor Green
exit 0
