# build_makexml_usage.ps1
# make-xml の使い方 (1枚スライド) を PowerPoint COM で作る
# Windows PowerShell 5.1 / PowerPoint が必要

$ErrorActionPreference = 'Stop'

function Pt($inch) { $inch * 72 }
function RGB($r, $g, $b) { $r + ($g * 256) + ($b * 65536) }

$NAVY    = RGB 31 56 100
$GRAY    = RGB 89 89 89
$LGRAY   = RGB 138 149 165
$BORDER  = RGB 157 195 224
$ARTBG   = RGB 247 250 253
$GREENBG = RGB 224 242 226
$GREENTX = RGB 30 123 52
$WHITE   = RGB 255 255 255
$DARK    = RGB 32 32 32
$ORANGE  = RGB 232 107 46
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
function File-Chip($x, $y, $w, $label, $chipBg, $chipTx, $tag) {
    RBox $x $y $w 0.46 $WHITE $BORDER | Out-Null
    $t = RBox ($x + 0.06) ($y + 0.09) 0.46 0.27 $chipBg $null
    Set-Text $t $tag 8 $true $chipTx 2 $FONT
    Add-Text ($x + 0.58) ($y + 0.1) ($w - 0.62) 0.28 $label 10.5 $true $DARK 1 $MONO | Out-Null
}

Box 0 0 13.333 0.1 $NAVY $null | Out-Null
Add-Text 0.3 0.26 12.73 0.3 'HOW TO USE - MAKE-XML' 10.5 $true (RGB 127 168 204) 2 $MONO | Out-Null
Add-Text 0.3 0.52 12.73 0.7 'make-xml の使い方' 29 $true $NAVY 2 $FONT | Out-Null
Add-Text 0.3 1.24 12.73 0.4 'コンソールログから unit2-config.xml を作って、ブラウザで確認する（4ステップ）' 13 $false $GRAY 2 $FONT | Out-Null

$steps = @(
    @{ Num = '1'; Color = (RGB 46 117 182); Title = '同じフォルダに置く';
       Desc = "make-xml.bat と make-xml.ps1 は`n必ず同じフォルダに置く"; Art = 'folder' },
    @{ Num = '2'; Color = (RGB 46 134 171); Title = 'ログを落とす';
       Desc = "コンソールログのファイルを`nmake-xml.bat の上に落とす"; Art = 'drop' },
    @{ Num = '3'; Color = (RGB 46 149 149); Title = 'XMLができあがり';
       Desc = "ログと同じフォルダに`nunit2-config.xml が作られる"; Art = 'xml' },
    @{ Num = '4'; Color = (RGB 53 158 143); Title = 'ブラウザで確認';
       Desc = "XMLをブラウザで開いて`nツリー表示になればOK"; Art = 'browser' }
)

$X0 = 0.3; $Y0 = 1.82; $CW = 2.98; $CH = 4.15; $GAP = 0.27
for ($i = 0; $i -lt 4; $i++) {
    $st = $steps[$i]
    $x = $X0 + $i * ($CW + $GAP)
    RBox $x $Y0 $CW $CH $WHITE $BORDER | Out-Null
    $hd = RBox $x $Y0 $CW 0.56 $st.Color $null
    Set-Text $hd ($st.Num + '  ' + $st.Title) 13.5 $true $WHITE 1 $FONT
    $ax = $x + 0.18; $ay = $Y0 + 0.74; $aw = $CW - 0.36; $ah = 2.3
    RBox $ax $ay $aw $ah $ARTBG $null | Out-Null
    switch ($st.Art) {
        'folder' {
            Box ($ax + 0.2) ($ay + 0.35) 1.0 0.7 (RGB 255 225 138) (RGB 217 180 74) | Out-Null
            Box ($ax + 0.38) ($ay + 0.53) 1.0 0.7 (RGB 255 236 168) (RGB 217 180 74) | Out-Null
            Add-Text ($ax + 0.44) ($ay + 0.68) 0.9 0.28 'フォルダ' 9.5 $true $GRAY 2 $FONT | Out-Null
            File-Chip ($ax + 0.55) ($ay + 1.35) 1.95 'make-xml.bat' (RGB 227 227 227) $GRAY 'BAT'
            File-Chip ($ax + 0.55) ($ay + 0.78) 1.95 'make-xml.ps1' (RGB 214 228 242) $NAVY 'PS1'
        }
        'drop' {
            File-Chip ($ax + 0.3) ($ay + 0.22) 1.95 'console.log' (RGB 227 227 227) $GRAY 'LOG'
            Add-Shape 36 ($ax + 1.05) ($ay + 0.8) 0.36 0.5 $ORANGE $null 1 | Out-Null
            RBox ($ax + 0.22) ($ay + 1.38) 2.11 0.6 (RGB 255 241 228) $ORANGE | Out-Null
            $t = RBox ($ax + 0.36) ($ay + 1.54) 0.46 0.27 (RGB 227 227 227) $null
            Set-Text $t 'BAT' 8 $true $GRAY 2 $FONT
            Add-Text ($ax + 0.88) ($ay + 1.55) 1.35 0.28 'make-xml.bat' 10.5 $true $DARK 1 $MONO | Out-Null
            Add-Text ($ax + 1.5) ($ay + 2.0) 1.1 0.28 'ここへ落とす' 9.5 $true $ORANGE 1 $FONT | Out-Null
        }
        'xml' {
            RBox ($ax + 0.3) ($ay + 0.35) ($aw - 0.6) 1.05 $WHITE $BORDER | Out-Null
            $t = RBox ($ax + 0.42) ($ay + 0.48) 0.55 0.3 $GREENBG $null
            Set-Text $t 'XML' 9.5 $true $GREENTX 2 $FONT
            Add-Text ($ax + 0.42) ($ay + 0.82) ($aw - 0.85) 0.32 'unit2-config.xml' 12.5 $true $NAVY 1 $MONO | Out-Null
            $ok = Oval ($ax + $aw - 0.78) ($ay + 1.5) 0.56 0.56 (RGB 53 158 143) $null
            Set-Text $ok 'OK' 11 $true $WHITE 2 $FONT
            Add-Text ($ax + 0.3) ($ay + 1.62) 1.6 0.3 '完成！' 13 $true $GREENTX 1 $FONT | Out-Null
        }
        'browser' {
            $bx = $ax + 0.12; $by = $ay + 0.15; $bw = $aw - 0.24; $bh = $ah - 0.3
            RBox $bx $by $bw $bh $WHITE $BORDER | Out-Null
            Box $bx $by $bw 0.3 (RGB 214 228 242) $null | Out-Null
            Oval ($bx + 0.09) ($by + 0.1) 0.08 0.08 (RGB 255 95 87) $null | Out-Null
            Oval ($bx + 0.24) ($by + 0.1) 0.08 0.08 (RGB 254 188 46) $null | Out-Null
            Oval ($bx + 0.39) ($by + 0.1) 0.08 0.08 (RGB 40 200 64) $null | Out-Null
            Add-Text ($bx + 0.62) ($by + 0.07) ($bw - 0.7) 0.2 'unit2-config.xml' 7.5 $false $GRAY 1 $MONO | Out-Null
            Add-Text ($bx + 0.12) ($by + 0.42) ($bw - 0.2) 1.2 "- <config version=`"11.1`">`n   - <devices>`n      - <entry name=`"...`">`n         <deviceconfig>`n         ..." 8.5 $false (RGB 46 117 182) 1 $MONO | Out-Null
            $okb = RBox ($bx + 0.55) ($by + $bh - 0.42) ($bw - 1.1) 0.32 $GREENBG $null
            Set-Text $okb 'ツリー表示 = OK' 9.5 $true $GREENTX 2 $FONT
        }
    }
    Add-Text ($x + 0.12) ($Y0 + 3.22) ($CW - 0.24) 0.85 $st.Desc 11 $false $GRAY 2 $FONT | Out-Null
    if ($i -lt 3) {
        Add-Shape 52 ($x + $CW + 0.015) ($Y0 + 1.9) 0.24 0.32 (RGB 127 168 204) $null 1 | Out-Null
    }
}

$note = RBox 0.3 6.22 12.73 0.66 $NAVY $null
Set-Text $note '注意：入力ログのファイル名はなんでもOK。出力される名前は unit2-config.xml で固定。エラー表示が出たらXMLが壊れている。' 12 $false $WHITE 1 $FONT
Add-Text 0.3 7.02 6.0 0.22 'make-xml 使い方' 9 $false $LGRAY 1 $FONT | Out-Null
Add-Text 10.33 7.02 2.7 0.22 '2026年12月10日' 9 $false $LGRAY 3 $FONT | Out-Null

$out = Join-Path $PSScriptRoot 'make-xml-usage.pptx'
$pres.SaveAs($out)
$pres.Close()
$pp.Quit()
Write-Host "Saved: $out"
