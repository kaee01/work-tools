<#
.SYNOPSIS
  ベンダー公式アドバイザリ(RSS)を毎日取得し、対象機器に関係する新規分だけCSV出力する。
.DESCRIPTION
  Windows PowerShell 5.1 / PowerShell 7 両対応。追加インストール・外部モジュール不要。
  - sources.csv : 取得先(ベンダー,取得先名,URL,有効)
  - targets.csv : 対象機器(ベンダー,製品名,稼働バージョン,キーワード)
                  キーワードは「;」区切り。空欄なら製品名で照合。
                  稼働バージョン空欄の機器は「要確認」になる。
  - 履歴 history.csv に出力済みキーを記録し、新規の「影響あり」「要確認」だけ出力。
  - 排他ロック(.lock)で手動実行と定期実行の重なりによる二重出力を防ぐ。
  - 取得失敗した取得先はログに記録し、取得できた分で処理を続ける。
    終了コード: 0=正常 / 2=一部取得失敗(出力は実施) / 1=致命的エラー・ロック中
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-Advisories.ps1
#>
[CmdletBinding()]
param(
    [string]$BaseDir = $PSScriptRoot,
    [string]$SourcesPath,
    [string]$TargetsPath,
    [string]$OutputDir,
    [string]$HistoryPath,
    [string]$LogPath,
    [switch]$NoFetchDetail
)

$ErrorActionPreference = 'Stop'
if (-not $BaseDir) { $BaseDir = (Get-Location).Path }
if (-not $SourcesPath) { $SourcesPath = Join-Path $BaseDir 'sources.csv' }
if (-not $TargetsPath) { $TargetsPath = Join-Path $BaseDir 'targets.csv' }
if (-not $OutputDir)   { $OutputDir   = Join-Path $BaseDir 'output' }
if (-not $HistoryPath) { $HistoryPath = Join-Path $BaseDir 'history.csv' }
if (-not $LogPath)     { $LogPath     = Join-Path $BaseDir 'logs\check.log' }

# TLS1.2 (PS5.1既定が古い場合の対策)
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

function Write-Log([string]$Message) {
    $line = '{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    Write-Host $line
    $dir = Split-Path -Parent $LogPath
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Add-Content -Path $LogPath -Value $line -Encoding UTF8
}

function ConvertTo-CsvField([string]$Value) {
    if ($null -eq $Value) { $Value = '' }
    return '"' + ($Value -replace '"', '""') + '"'
}

function Write-Utf8BomCsv([string]$Path, [string[]]$Lines) {
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $enc = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllLines($Path, $Lines, $enc)
}

# バージョン比較: "11.1.6-h40" / "2.3.7.10" / "20.15.6.1" 等を数値列+h番号で比較。
# 比較できない表記は $null を返す(=要確認)。
function ConvertTo-VersionParts([string]$Version) {
    if ([string]::IsNullOrWhiteSpace($Version)) { return $null }
    $v = $Version.Trim()
    $h = 0
    if ($v -match '^(.+?)-h(\d+)$') { $v = $Matches[1]; $h = [int]$Matches[2] }
    elseif ($v -match '-') { return $null }
    $parts = @()
    foreach ($p in ($v -split '\.')) {
        if ($p -notmatch '^\d+$') { return $null }
        $parts += [int]$p
    }
    if ($parts.Count -eq 0) { return $null }
    return ,@($parts + $h)
}
function Compare-Version([string]$A, [string]$B) {
    $pa = ConvertTo-VersionParts $A; $pb = ConvertTo-VersionParts $B
    if ($null -eq $pa -or $null -eq $pb) { return $null }
    $len = [Math]::Max($pa.Count, $pb.Count)
    for ($i = 0; $i -lt $len; $i++) {
        $x = 0; $y = 0
        if ($i -lt $pa.Count) { $x = $pa[$i] }
        if ($i -lt $pb.Count) { $y = $pb[$i] }
        if ($x -lt $y) { return -1 }
        if ($x -gt $y) { return 1 }
    }
    return 0
}

# 本文から影響範囲を推定する。戻り値: @{判定; 根拠}
# 対応パターン(英語アドバイザリの定型表現):
#   "versions earlier than X" / "prior to X" / "before X"      -> X未満が影響
#   "X and earlier" / "X or earlier"                            -> X以下が影響
#   "fixed in X" / "upgrade to X"                               -> X未満が影響(要確認寄りだが根拠明記)
#   "X through Y" / "X to Y"                                    -> X以上Y以下が影響
function Get-ImpactJudgment([string]$Text, [string]$RunningVersion) {
    if ([string]::IsNullOrWhiteSpace($RunningVersion)) {
        return @{ Judgment = '要確認'; Reason = '稼働バージョン未登録のため判定不能' }
    }
    if ($null -eq (ConvertTo-VersionParts $RunningVersion)) {
        return @{ Judgment = '要確認'; Reason = "稼働バージョン表記を比較できない: $RunningVersion" }
    }
    $ver = '(\d+(?:\.\d+){1,3}(?:-h\d+)?)'
    # 複数の範囲・境界が書かれている場合(ブランチ別など)は全て評価し、
    # 影響あり > 要確認 > 影響なし の安全側を採る。誤って影響なしにしないため。
    $judgments = New-Object System.Collections.ArrayList
    foreach ($m in [regex]::Matches($Text, "(?i)$ver\s+(?:through|to)\s+$ver")) {
        $lo = Compare-Version $RunningVersion $m.Groups[1].Value
        $hi = Compare-Version $RunningVersion $m.Groups[2].Value
        if ($null -ne $lo -and $null -ne $hi) {
            if ($lo -ge 0 -and $hi -le 0) { [void]$judgments.Add(@{ Judgment='影響あり'; Reason="影響範囲 $($m.Groups[1].Value)～$($m.Groups[2].Value) に稼働 $RunningVersion が含まれる" }) }
            else { [void]$judgments.Add(@{ Judgment='影響なし'; Reason="影響範囲 $($m.Groups[1].Value)～$($m.Groups[2].Value) に稼働 $RunningVersion は含まれない" }) }
        }
    }
    foreach ($m in [regex]::Matches($Text, "(?i)(?:earlier than|prior to|before|less than)\s+$ver")) {
        $c = Compare-Version $RunningVersion $m.Groups[1].Value
        if ($null -ne $c) {
            if ($c -lt 0) { [void]$judgments.Add(@{ Judgment='影響あり'; Reason="$($m.Groups[1].Value) 未満が影響、稼働 $RunningVersion" }) }
            else { [void]$judgments.Add(@{ Judgment='影響なし'; Reason="$($m.Groups[1].Value) 未満が影響、稼働 $RunningVersion は対象外" }) }
        }
    }
    foreach ($m in [regex]::Matches($Text, "(?i)$ver\s+(?:and|or)\s+earlier")) {
        $c = Compare-Version $RunningVersion $m.Groups[1].Value
        if ($null -ne $c) {
            if ($c -le 0) { [void]$judgments.Add(@{ Judgment='影響あり'; Reason="$($m.Groups[1].Value) 以下が影響、稼働 $RunningVersion" }) }
            else { [void]$judgments.Add(@{ Judgment='影響なし'; Reason="$($m.Groups[1].Value) 以下が影響、稼働 $RunningVersion は対象外" }) }
        }
    }
    foreach ($m in [regex]::Matches($Text, "(?i)(?:fixed in|upgrade to|update to)\s+(?:version\s+)?$ver")) {
        $c = Compare-Version $RunningVersion $m.Groups[1].Value
        if ($null -ne $c) {
            if ($c -lt 0) { [void]$judgments.Add(@{ Judgment='要確認'; Reason="修正版 $($m.Groups[1].Value) より古い稼働 $RunningVersion。影響範囲の明記がないため要確認" }) }
            else { [void]$judgments.Add(@{ Judgment='影響なし'; Reason="修正版 $($m.Groups[1].Value) 以上で稼働中: $RunningVersion" }) }
        }
    }
    foreach ($level in @('影響あり','要確認')) {
        foreach ($j in $judgments) { if ($j.Judgment -eq $level) { return $j } }
    }
    if ($judgments.Count -eq 1) { return $judgments[0] }
    if ($judgments.Count -gt 1) {
        return @{ Judgment='要確認'; Reason="複数の影響範囲が記載され稼働 $RunningVersion の該当を一意に判定できないため要確認" }
    }
    return @{ Judgment='要確認'; Reason='影響バージョン範囲を本文から特定できない' }
}

function Get-AdvisoryId([string]$Title, [string]$Link, [string]$Guid) {
    foreach ($s in @($Title, $Link, $Guid)) {
        if ($s -match '(PAN-SA-\d{4}-\d+|FG-IR-\d{2}-\d+|cisco-sa-[A-Za-z0-9\-]+)') { return $Matches[1] }
    }
    foreach ($s in @($Title, $Link, $Guid)) {
        if ($s -match '(CVE-\d{4}-\d+)') { return $Matches[1] }
    }
    if ($Guid) { return $Guid }
    return $Link
}
function Get-CveList([string]$Text) {
    $found = [regex]::Matches($Text, 'CVE-\d{4}-\d+') | ForEach-Object { $_.Value } | Select-Object -Unique
    return ($found -join ';')
}

function Get-FeedContent([string]$Url) {
    if ($Url -match '^https?://') {
        $resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec 60 -Headers @{ 'User-Agent' = 'vuln-watch-local/1.0' }
        return $resp.Content
    }
    # ローカルファイル(テスト・オフライン確認用)
    $path = $Url -replace '^file://', ''
    return [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
}

function Get-DetailText([string]$Url) {
    try {
        $resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec 60 -Headers @{ 'User-Agent' = 'vuln-watch-local/1.0' }
        $html = $resp.Content
        $text = [regex]::Replace($html, '(?is)<script.*?</script>|<style.*?</style>', ' ')
        $text = [regex]::Replace($text, '(?s)<[^>]+>', ' ')
        $text = [System.Net.WebUtility]::HtmlDecode($text)
        return ($text -replace '\s+', ' ')
    } catch {
        Write-Log "詳細取得失敗: $Url ($($_.Exception.Message))"
        return ''
    }
}

# ---- 排他ロック ----
$lockPath = Join-Path $BaseDir '.check-advisories.lock'
$lockStream = $null
try {
    $lockStream = [System.IO.File]::Open($lockPath, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
} catch {
    Write-Log '別の実行が動作中のため終了します(二重出力防止)。'
    exit 1
}

$exitCode = 0
try {
    if (-not (Test-Path $SourcesPath)) { throw "取得先設定がありません: $SourcesPath" }
    if (-not (Test-Path $TargetsPath)) { throw "対象機器CSVがありません: $TargetsPath" }
    $sources = @(Import-Csv -Path $SourcesPath -Encoding UTF8 | Where-Object { $_.'有効' -ne '0' -and $_.URL })
    $targets = @(Import-Csv -Path $TargetsPath -Encoding UTF8 | Where-Object { $_.'製品名' })
    Write-Log "開始: 取得先 $($sources.Count) 件 / 対象機器 $($targets.Count) 件"

    $historyKeys = @{}
    if (Test-Path $HistoryPath) {
        foreach ($row in @(Import-Csv -Path $HistoryPath -Encoding UTF8)) {
            if ($row.Key) { $historyKeys[$row.Key] = $true }
        }
    }

    $now = Get-Date
    $detectedAt = $now.ToString('yyyy-MM-dd HH:mm:ss')
    $results = New-Object System.Collections.ArrayList
    $newKeys = New-Object System.Collections.ArrayList
    $failCount = 0

    foreach ($src in $sources) {
        $vendor = $src.'ベンダー'
        try {
            $content = Get-FeedContent $src.URL
            [xml]$xml = $content
            $items = @($xml.rss.channel.item)
            if ($items.Count -eq 0 -and $xml.feed.entry) { $items = @($xml.feed.entry) }
            Write-Log "取得OK: $vendor $($src.'取得先名') ($($items.Count) 件)"
        } catch {
            $failCount++
            Write-Log "取得失敗: $vendor $($src.'取得先名') $($src.URL) ($($_.Exception.Message))"
            continue
        }

        foreach ($item in $items) {
            $title = [string]$item.title
            $link  = [string]$item.link
            if ($item.link.href) { $link = [string]$item.link.href }
            $desc  = [string]$item.description
            if (-not $desc -and $item.summary) { $desc = [string]$item.summary }
            $descPlain = ([regex]::Replace($desc, '(?s)<[^>]+>', ' ')) -replace '\s+', ' '
            $descText = [System.Net.WebUtility]::HtmlDecode($descPlain)
            $pubDate = [string]$item.pubDate
            if (-not $pubDate -and $item.published) { $pubDate = [string]$item.published }
            $guid = [string]$item.guid
            $advisoryId = Get-AdvisoryId $title $link $guid
            $text = "$title $descText"

            foreach ($t in ($targets | Where-Object { $_.'ベンダー' -eq $vendor })) {
                $keywords = @()
                if ($t.'キーワード') { $keywords = @($t.'キーワード' -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                if ($keywords.Count -eq 0) { $keywords = @($t.'製品名') }
                $matched = $false
                foreach ($kw in $keywords) {
                    if ($text -match [regex]::Escape($kw)) { $matched = $true; break }
                }
                if (-not $matched) { continue }

                $judgeText = $text
                $judge = Get-ImpactJudgment $judgeText $t.'稼働バージョン'
                if ($judge.Judgment -eq '要確認' -and $judge.Reason -match '特定できない' -and -not $NoFetchDetail -and $link -match '^https?://') {
                    $detail = Get-DetailText $link
                    if ($detail) {
                        $judgeText = "$text $detail"
                        $judge = Get-ImpactJudgment $judgeText $t.'稼働バージョン'
                    }
                }
                if ($judge.Judgment -eq '影響なし') { continue }

                $key = '{0}|{1}|{2}|{3}' -f $vendor, $advisoryId, $t.'製品名', $t.'稼働バージョン'
                if ($historyKeys.ContainsKey($key)) { continue }
                if ($newKeys -contains $key) { continue }

                $row = [ordered]@{
                    '検出日時' = $detectedAt; 'ベンダー' = $vendor; '対象製品' = $t.'製品名'
                    '稼働バージョン' = $t.'稼働バージョン'; 'アドバイザリID' = $advisoryId
                    'CVE' = (Get-CveList $judgeText); 'タイトル' = $title; '公開日' = $pubDate
                    '影響判定' = $judge.Judgment; '判定根拠' = $judge.Reason; '公式URL' = $link
                }
                [void]$results.Add($row)
                [void]$newKeys.Add($key)
            }
        }
    }

    # 出力(新規0件でもヘッダーのみ出力)
    $headers = @('検出日時','ベンダー','対象製品','稼働バージョン','アドバイザリID','CVE','タイトル','公開日','影響判定','判定根拠','公式URL')
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add((($headers | ForEach-Object { ConvertTo-CsvField $_ }) -join ','))
    foreach ($r in $results) {
        [void]$lines.Add((($headers | ForEach-Object { ConvertTo-CsvField ([string]$r[$_]) }) -join ','))
    }
    $outName = '新規アドバイザリ_{0}.csv' -f $now.ToString('yyyyMMdd_HHmmss')
    $outPath = Join-Path $OutputDir $outName
    Write-Utf8BomCsv $outPath ([string[]]$lines.ToArray())
    Write-Log "出力: $outPath (新規 $($results.Count) 件)"

    # CSVに書き出せた分だけ履歴へ登録
    if ($newKeys.Count -gt 0) {
        $histLines = @()
        if (-not (Test-Path $HistoryPath)) { $histLines += '"Key","登録日時"' }
        foreach ($k in $newKeys) { $histLines += ('{0},{1}' -f (ConvertTo-CsvField $k), (ConvertTo-CsvField $detectedAt)) }
        $enc = New-Object System.Text.UTF8Encoding($true)
        [System.IO.File]::AppendAllLines($HistoryPath, [string[]]$histLines, $enc)
    }

    if ($failCount -gt 0) {
        Write-Log "一部取得失敗: $failCount 件(失敗分は次回再判定)"
        $exitCode = 2
    }
    Write-Log '終了'
} catch {
    Write-Log "致命的エラー: $($_.Exception.Message)"
    $exitCode = 1
} finally {
    if ($lockStream) { $lockStream.Close(); $lockStream.Dispose() }
}
exit $exitCode
