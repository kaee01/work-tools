# build_rootca_slide.ps1
# ルートCA証明書・秘密鍵の取得対応 調査フローと現状結果 (1枚サマリ)
# PowerPoint COM automation / Windows PowerShell 5.1
# 起動は run_build_rootca_slide.bat から (ExecutionPolicy回避のため)

$ErrorActionPreference = 'Stop'
$LogFile = Join-Path $PSScriptRoot 'build_rootca_slide_error.txt'

function Pt($inch) { $inch * 72 }
function RGB($r, $g, $b) { $r + ($g * 256) + ($b * 65536) }

try {

$NAVY   = RGB 31 56 100
$GRAY   = RGB 89 89 89
$LGRAY  = RGB 138 149 165
$BORDER = RGB 157 195 224
$LIGHT  = RGB 242 246 251
$ARTBG  = RGB 247 250 253
$GREENBG = RGB 224 242 226
$GREENTX = RGB 30 123 52
$REDBG   = RGB 253 228 228
$REDTX   = RGB 192 0 0
$AMBERBG = RGB 255 243 214
$AMBERTX = RGB 156 101 0
$WHITE   = RGB 255 255 255
$GOLD    = RGB 232 168 19
$FONT    = 'Meiryo UI'
$MONO    = 'Consolas'

$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
try { $pp.DisplayAlerts = 1 } catch {}
$pres = $pp.Presentations.Add()
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540
$slide = $pres.Slides.Add(1, 12)

function Add-Shape($type, $x, $y, $w, $h, $fill, $line, $lineW) {
    $s = $slide.Shapes.AddShape($type, (Pt $x), (Pt $y), (Pt $w), (Pt $h))
    if ($null -eq $fill) { $s.Fill.Visible = 0 } else { $s.Fill.ForeColor.RGB = $fill }
    if ($null -eq $line) { $s.Line.Visible = 0 } else { $s.Line.ForeColor.RGB = $line; $s.Line.Weight = $lineW }
    try { $s.Shadow.Visible = 0 } catch {}
    return $s
}
function Box($x, $y, $w, $h, $fill, $line) { Add-Shape 1 $x $y $w $h $fill $line 1 }
function RBox($x, $y, $w, $h, $fill, $line) {
    $s = Add-Shape 5 $x $y $w $h $fill $line 1
    try { $s.Adjustments.Item(1) = 0.06 } catch {}
    return $s
}
function Oval($x, $y, $w, $h, $fill, $line) { Add-Shape 9 $x $y $w $h $fill $line 1 }
function Set-Text($s, $text, $size, $bold, $color, $align, $font) {
    $tf = $s.TextFrame
    $tf.WordWrap = -1
    $tf.VerticalAnchor = 3
    $tf.MarginLeft = 4; $tf.MarginRight = 4; $tf.MarginTop = 0; $tf.MarginBottom = 0
    $tr = $tf.TextRange
    $tr.Text = $text
    $tr.Font.Size = $size
    if ($bold) { $tr.Font.Bold = -1 } else { $tr.Font.Bold = 0 }
    $tr.Font.Name = $font
    $tr.Font.Color.RGB = $color
    $tr.ParagraphFormat.Alignment = $align
}
function Add-Text($x, $y, $w, $h, $text, $size, $bold, $color, $align, $font) {
    $tb = $slide.Shapes.AddTextbox(1, (Pt $x), (Pt $y), (Pt $w), (Pt $h))
    $tb.TextFrame.WordWrap = -1
    $tb.TextFrame.MarginLeft = 3; $tb.TextFrame.MarginRight = 3
    $tb.TextFrame.MarginTop = 0; $tb.TextFrame.MarginBottom = 0
    $tr = $tb.TextFrame.TextRange
    $tr.Text = $text
    $tr.Font.Size = $size
    if ($bold) { $tr.Font.Bold = -1 } else { $tr.Font.Bold = 0 }
    $tr.Font.Name = $font
    $tr.Font.Color.RGB = $color
    $tr.ParagraphFormat.Alignment = $align
    return $tb
}

Box 0 0 13.333 0.1 $NAVY $null | Out-Null

Add-Text 0.3 0.24 12.73 0.3 'ROOT CA CERTIFICATE & PRIVATE KEY - INVESTIGATION SUMMARY' 10.5 $true (RGB 127 168 204) 2 $MONO | Out-Null
Add-Text 0.3 0.5 12.73 0.72 'ルートCA証明書・秘密鍵の取得対応 調査フローと現状結果' 27 $true $NAVY 2 $FONT | Out-Null
Add-Text 0.3 1.22 12.73 0.4 '調査対象：vManageおよび構築用Windows端末におけるCA証明書と秘密鍵の探索' 13 $false $GRAY 2 $FONT | Out-Null
$chip = RBox 11.35 0.28 1.55 0.42 $AMBERBG $null
Set-Text $chip '対応中' 11.5 $true $AMBERTX 2 $FONT

$cols = @(
    @{ Head = '1. vManage GUI からの取得'; Color = (RGB 46 117 182); Caption = 'ルートCA証明書の取得';
       Badge = '取得完了 (root-ca.crt)'; BadgeBg = $GREENBG; BadgeTx = $GREENTX;
       Desc = "vManage管理画面より`nルートCA証明書を取得"; Art = 'gui' },
    @{ Head = '2. vManage CLI (vshell) 調査'; Color = (RGB 46 134 171); Caption = '証明書・秘密鍵の格納先調査';
       Badge = '格納先調査（未検出）'; BadgeBg = $AMBERBG; BadgeTx = $AMBERTX;
       Desc = "vshell等で証明書・秘密鍵の`n保管ディレクトリを探索"; Art = 'term' },
    @{ Head = '3. 構築用Windows端末の検索'; Color = (RGB 46 149 149); Caption = 'ファイル検索（.key/.pem）';
       Badge = 'x 該当ファイルなし'; BadgeBg = $REDBG; BadgeTx = $REDTX;
       Desc = "作業端末内のローカルドライブ、`n構築資材フォルダを検索"; Art = 'search' },
    @{ Head = '4. MMC（証明書ストア）確認'; Color = (RGB 53 158 143); Caption = 'Windows証明書ストア確認';
       Badge = 'x 秘密鍵なし（証明書のみ）'; BadgeBg = $REDBG; BadgeTx = $REDTX;
       Desc = "MMC経由で秘密鍵の有無を`n確認するが保持形跡なし"; Art = 'mmc' }
)

$X0 = 0.3; $Y0 = 1.78; $CW = 2.98; $CH = 3.72; $GAP = 0.27
for ($i = 0; $i -lt 4; $i++) {
    $c = $cols[$i]
    $x = $X0 + $i * ($CW + $GAP)
    RBox $x $Y0 $CW $CH $WHITE $BORDER | Out-Null
    $hd = RBox $x $Y0 $CW 0.52 $c.Color $null
    Set-Text $hd $c.Head 12.5 $true $WHITE 2 $FONT
    $ax = $x + 0.18; $ay = $Y0 + 0.66; $aw = $CW - 0.36; $ah = 1.24
    RBox $ax $ay $aw $ah $ARTBG $null | Out-Null
    switch ($c.Art) {
        'term' {
            $t = RBox ($ax + 0.06) ($ay + 0.06) ($aw - 0.12) ($ah - 0.12) (RGB 30 30 30) $null
            Set-Text $t 'vshell: find / -name "*.key"' 10.5 $false (RGB 126 227 138) 1 $MONO
        }
        'gui' {
            RBox ($ax + 0.14) ($ay + 0.1) ($aw - 0.28) ($ah - 0.2) $WHITE $BORDER | Out-Null
            Box ($ax + 0.14) ($ay + 0.1) ($aw - 0.28) 0.24 (RGB 214 228 242) $null | Out-Null
            Add-Text ($ax + 0.72) ($ay + 0.12) ($aw - 0.8) 0.2 'vManage Web Dashboard' 7.5 $false $GRAY 1 $FONT | Out-Null
            Box ($ax + 0.23) ($ay + 0.42) 0.38 ($ah - 0.6) (RGB 234 241 248) $null | Out-Null
            Box ($ax + 0.71) ($ay + 0.44) ($aw - 0.86) 0.12 (RGB 214 228 242) $null | Out-Null
            Box ($ax + 0.71) ($ay + 0.62) ($aw - 0.86) 0.12 (RGB 214 228 242) $null | Out-Null
            $fc = RBox ($ax + $aw - 1.2) ($ay + 0.76) 0.98 0.3 $GREENBG $null
            Set-Text $fc 'root-ca.crt' 8 $true $GREENTX 2 $MONO
        }
        'search' {
            Box ($ax + 0.26) ($ay + 0.18) 1.0 0.68 (RGB 255 225 138) (RGB 217 180 74) | Out-Null
            Box ($ax + 0.46) ($ay + 0.36) 1.0 0.68 (RGB 255 236 168) (RGB 217 180 74) | Out-Null
            $sb = RBox ($ax + 0.56) ($ay + 0.28) ($aw - 0.8) 0.44 $WHITE $BORDER
            Set-Text $sb '*.key / *.pem' 12 $true $GRAY 2 $MONO
            Oval ($ax + $aw - 0.6) ($ay + 0.56) 0.4 0.4 $null (RGB 46 90 136) | Out-Null
        }
        'mmc' {
            RBox ($ax + 0.14) ($ay + 0.1) ($aw - 0.28) ($ah - 0.2) $WHITE $BORDER | Out-Null
            Box ($ax + 0.14) ($ay + 0.1) ($aw - 0.28) 0.24 (RGB 227 227 227) $null | Out-Null
            Add-Text ($ax + 0.24) ($ay + 0.13) ($aw - 0.48) 0.2 'Microsoft Management Console' 7 $false $GRAY 1 $MONO | Out-Null
            Box ($ax + 0.26) ($ay + 0.46) 0.72 0.12 (RGB 214 228 242) $null | Out-Null
            Box ($ax + 0.38) ($ay + 0.65) 0.72 0.12 (RGB 231 238 247) $null | Out-Null
            Box ($ax + 0.38) ($ay + 0.84) 0.72 0.12 (RGB 231 238 247) $null | Out-Null
            $xb = Oval ($ax + $aw - 0.74) ($ay + 0.46) 0.42 0.42 $REDBG $null
            Set-Text $xb 'x' 14 $true $REDTX 2 $FONT
        }
    }
    Add-Text ($x + 0.1) ($Y0 + 2.0) ($CW - 0.2) 0.4 $c.Caption 13 $true $NAVY 2 $FONT | Out-Null
    $b = RBox ($x + 0.28) ($Y0 + 2.5) ($CW - 0.56) 0.42 $c.BadgeBg $null
    Set-Text $b $c.Badge 11 $true $c.BadgeTx 2 $FONT
    Add-Text ($x + 0.12) ($Y0 + 3.02) ($CW - 0.24) 0.6 $c.Desc 10 $false $GRAY 2 $FONT | Out-Null
    if ($i -lt 3) {
        Add-Shape 52 ($x + $CW + 0.015) ($Y0 + 1.6) 0.24 0.3 (RGB 127 168 204) $null 1 | Out-Null
    }
}

$BY = 5.72; $BH = 1.5
RBox $X0 $BY 8.35 $BH $WHITE $BORDER | Out-Null
$rh = RBox $X0 $BY 8.35 0.45 $NAVY $null
Set-Text $rh '【調査結果】ルートCA証明書：取得済み ／ 対になる秘密鍵：未取得・所在不明' 12.5 $true $WHITE 1 $FONT
$cert = Oval ($X0 + 0.28) ($BY + 0.66) 0.44 0.44 $GREENBG $null
Set-Text $cert 'OK' 10 $true $GREENTX 2 $FONT
Add-Text ($X0 + 0.85) ($BY + 0.6) 3.3 0.85 "Root CA Certificate`n（取得済み）" 13.5 $true $NAVY 1 $FONT | Out-Null
Box ($X0 + 4.25) ($BY + 0.6) 0.02 0.8 $BORDER $null | Out-Null
$keyc = Oval ($X0 + 4.5) ($BY + 0.66) 0.44 0.44 (RGB 253 240 213) $null
Set-Text $keyc '?' 14 $true $GOLD 2 $FONT
Add-Text ($X0 + 5.07) ($BY + 0.6) 3.1 0.85 "未取得・所在不明`n(No Key Found)" 13.5 $true $REDTX 1 $FONT | Out-Null

$NX = $X0 + 8.6
RBox $NX $BY 4.13 $BH $LIGHT $BORDER | Out-Null
$env = Oval ($NX + 0.2) ($BY + 0.18) 0.4 0.4 $WHITE $BORDER
Set-Text $env 'Mail' 8 $true (RGB 46 90 136) 2 $FONT
Add-Text ($NX + 0.7) ($BY + 0.14) 3.3 0.4 '【次の対応】 構築担当者への確認' 12.5 $true $NAVY 1 $FONT | Out-Null
Add-Text ($NX + 0.22) ($BY + 0.62) 3.75 0.85 "構築担当者への確認・ヒアリング実施`n「構築時の秘密鍵の保管場所・投入方法について確認中」" 11 $false $NAVY 1 $FONT | Out-Null

Box 0.3 7.18 12.73 0.02 (RGB 214 228 242) $null | Out-Null
Add-Text 0.3 7.24 6.0 0.22 'ルートCA証明書・秘密鍵 取得対応 調査サマリ' 9 $false $LGRAY 1 $FONT | Out-Null
Add-Text 10.33 7.24 2.7 0.22 '2026年12月10日' 9 $false $LGRAY 3 $FONT | Out-Null

$out = Join-Path $PSScriptRoot 'rootca-investigation-summary.pptx'
$pres.SaveAs($out)
$pres.Close()
$pp.Quit()
Write-Host "Saved: $out"

} catch {
    $msg = $_.Exception.Message + "`n" + $_.ScriptStackTrace
    $msg | Out-File -FilePath $LogFile -Encoding UTF8
    Write-Host "ERROR: $msg"
    Write-Host "Error details saved to: $LogFile"
}
