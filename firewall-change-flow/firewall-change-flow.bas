Option Explicit

' ============================================================
' FW変更管理表を作ってと言われたら（作り方・考え方）
' PowerPoint VBA: スライド1枚を図形と文字で新規作成します。
'
' 使い方:
'   1. PowerPointで Alt+F11 を押してVBEを開く
'   2. 挿入 > 標準モジュール を追加する
'   3. このコードを全て貼り付ける
'   4. CreateFwChangeFlowSlide を実行する（F5）
'   ※ 新しいプレゼンテーション（16:9）が作られます。
'      既存の資料には影響しません。必要なスライドだけコピーしてください。
' ============================================================

Private mBg As Long, mCard As Long, mInk As Long, mPrimary As Long
Private mTitle As Long, mAccent As Long, mBorder As Long
Private mLight As Long, mLightTeal As Long, mMuted As Long, mWhite As Long

Public Sub CreateFwChangeFlowSlide()
    Dim pres As Presentation
    Dim sld As Slide
    Dim cx(1 To 4) As Single
    Dim i As Long

    mBg = RGB(&HF5, &HF7, &HFA)
    mCard = RGB(&HFF, &HFF, &HFF)
    mInk = RGB(&H1B, &H24, &H30)
    mPrimary = RGB(&H36, &H5A, &H7E)
    mTitle = RGB(&H2E, &H4A, &H63)
    mAccent = RGB(&H0E, &H7C, &H86)
    mBorder = RGB(&HB9, &HC9, &HD6)
    mLight = RGB(&HE8, &HEE, &HF3)
    mLightTeal = RGB(&HD9, &HEA, &HEB)
    mMuted = RGB(&H5A, &H66, &H73)
    mWhite = RGB(&HFF, &HFF, &HFF)

    Set pres = Presentations.Add(msoTrue)
    pres.PageSetup.SlideWidth = 960    ' 13.333 inch (16:9)
    pres.PageSetup.SlideHeight = 540   ' 7.5 inch
    Set sld = pres.Slides.Add(1, ppLayoutBlank)
    AddBox sld, msoShapeRectangle, 0, 0, 960, 540, mBg, -1, 0

    AddText sld, 40, 16, 880, 44, "FW変更管理表を作ってと言われたら", _
        28, True, mTitle, ppAlignCenter
    AddText sld, 40, 62, 880, 24, _
        "作り方・考え方 ― 要件表から上位会社レビューまで（今回はここまで）", _
        13, True, mPrimary, ppAlignCenter

    cx(1) = 23: cx(2) = 257: cx(3) = 491: cx(4) = 725
    For i = 1 To 3
        AddBox sld, msoShapeRightArrow, cx(i) + 213, 198, 20, 16, _
            mPrimary, -1, 0
    Next i

    DrawStep1 sld, cx(1)
    DrawStep2 sld, cx(2)
    DrawStep3 sld, cx(3)
    DrawStep4 sld, cx(4)

    AddText sld, 40, 498, 880, 22, _
        "※この資料は、半永久的に使えるように作成しています。", _
        11, True, mMuted, ppAlignCenter
End Sub

Private Sub DrawStep1(ByVal sld As Slide, ByVal cx As Single)
    Dim tblShape As Shape
    Dim tbl As Table
    Dim r As Long, c As Long
    Dim head(1 To 3) As String

    AddCard sld, cx, 1, "要件表に" & vbCrLf & "列を追加する"
    AddText sld, cx + 12, 166, 188, 20, "各社からの依頼が「要件表」", _
        10.5, True, mInk, ppAlignLeft
    AddText sld, cx + 12, 190, 188, 50, _
        "IPv4の列にIPアドレスが記載されている。私だったら、その横に列を追加する。", _
        10, False, mInk, ppAlignLeft

    Set tblShape = sld.Shapes.AddTable(5, 3, cx + 12, 246, 188, 148)
    Set tbl = tblShape.Table
    tbl.FirstRow = False
    tbl.HorizBanding = False
    tbl.Columns(1).Width = 52
    tbl.Columns(2).Width = 76
    tbl.Columns(3).Width = 60
    tbl.Rows(1).Height = 34
    For r = 2 To 5
        tbl.Rows(r).Height = 28.5
    Next r

    head(1) = "IPv4"
    head(2) = "アドレス" & vbCrLf & "オブジェクト" & vbCrLf & "（追加）"
    head(3) = "サービス" & vbCrLf & "オブジェクト"
    For c = 1 To 3
        SetCell tbl, 1, c, head(c), 7.5, True, mInk, mLight
    Next c
    For r = 2 To 5
        SetCell tbl, r, 1, "IPアドレス", 9, True, mMuted, mCard
        SetCell tbl, r, 2, "記入する", 9.5, True, mAccent, mCard
        SetCell tbl, r, 3, "記入する", 9.5, True, mAccent, mCard
    Next r

    AddCallout sld, cx + 12, 448, 188, 28, "まず、オブジェクトを書く欄を作る", 10.5
End Sub

Private Sub SetCell(ByVal tbl As Table, ByVal r As Long, ByVal c As Long, _
    ByVal txt As String, ByVal fontSize As Single, ByVal isBold As Boolean, _
    ByVal foreColor As Long, ByVal fillColor As Long)
    Dim cel As Cell
    Set cel = tbl.Cell(r, c)
    ' PowerPointのCellにFill/Margin/VerticalAnchorは無い（BordersとShapeのみ）。
    ' 塗りは cel.Shape.Fill、余白と縦位置は cel.Shape.TextFrame 経由で設定する。
    cel.Shape.Fill.Solid
    cel.Shape.Fill.ForeColor.RGB = fillColor
    With cel.Shape.TextFrame
        .MarginLeft = 1: .MarginRight = 1
        .MarginTop = 1: .MarginBottom = 1
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = ppAlignCenter
        With .TextRange.Font
            .Name = "Yu Gothic UI"
            .NameFarEast = "Yu Gothic UI"
            .Size = fontSize
            .Bold = IIf(isBold, msoTrue, msoFalse)
            .Color.RGB = foreColor
        End With
    End With
    SetBorder cel, ppBorderTop
    SetBorder cel, ppBorderLeft
    SetBorder cel, ppBorderBottom
    SetBorder cel, ppBorderRight
End Sub

Private Sub SetBorder(ByVal cel As Cell, ByVal borderType As PpBorderType)
    With cel.Borders(borderType)
        .Visible = msoTrue
        .ForeColor.RGB = mBorder
        .Weight = 0.75
    End With
End Sub

Private Sub DrawStep2(ByVal sld As Slide, ByVal cx As Single)
    Dim shp As Shape

    AddCard sld, cx, 2, "IPを検索して" & vbCrLf & "オブジェクトを記入"
    AddText sld, cx + 12, 166, 188, 20, "FW変更管理表で Ctrl＋F 検索", _
        10.5, True, mInk, ppAlignLeft
    AddText sld, cx + 12, 190, 188, 78, _
        "IPアドレスを検索し、アドレスオブジェクトを見つけて、要件表の追加した列に記載する。" & _
        "サービスオブジェクトも記載する。", _
        10, False, mInk, ppAlignLeft

    Set shp = AddBox(sld, msoShapeRoundedRectangle, cx + 12, 282, 74, 26, _
        mCard, mBorder, 1)
    SetShapeText shp, "IPアドレス", 10.5, True, mInk
    Set shp = AddBox(sld, msoShapeRoundedRectangle, cx + 12, 314, 38, 19, _
        mCard, mMuted, 1)
    SetShapeText shp, "Ctrl", 9, True, mInk
    AddText sld, cx + 51, 314, 14, 19, "＋", 9, True, mMuted, ppAlignCenter
    Set shp = AddBox(sld, msoShapeRoundedRectangle, cx + 66, 314, 22, 19, _
        mCard, mMuted, 1)
    SetShapeText shp, "F", 9, True, mInk

    AddBox sld, msoShapeRightArrow, cx + 94, 292, 26, 14, mAccent, -1, 0

    Set shp = AddBox(sld, msoShapeFoldedCorner, cx + 132, 274, 40, 50, _
        mLightTeal, mAccent, 1.5)
    SetShapeText shp, "×", 24, True, mAccent
    AddText sld, cx + 122, 328, 60, 32, "FW変更" & vbCrLf & "管理表", _
        9.5, True, mInk, ppAlignCenter

    Set shp = AddBox(sld, msoShapeOval, cx + 12, 420, 17, 17, mAccent, -1, 0)
    SetShapeText shp, "✓", 10, True, mWhite
    AddText sld, cx + 36, 419, 164, 20, "見つかったら記入する", _
        10.5, True, mInk, ppAlignLeft
    Set shp = AddBox(sld, msoShapeOval, cx + 12, 448, 17, 17, mMuted, -1, 0)
    SetShapeText shp, "→", 10, True, mWhite
    AddText sld, cx + 36, 447, 164, 20, "全部埋めるまで繰り返す", _
        10.5, True, mInk, ppAlignLeft
End Sub

Private Sub DrawStep3(ByVal sld As Slide, ByVal cx As Single)
    Dim shp As Shape
    Dim i As Long
    Dim gx As Single, gy As Single

    AddCard sld, cx, 3, "載っていないものは" & vbCrLf & "「新規」で作成"
    AddText sld, cx + 12, 166, 188, 36, _
        "FW設定資料に載っていないアドレスオブジェクトがある", _
        10.5, True, mInk, ppAlignLeft
    AddText sld, cx + 12, 206, 188, 38, _
        "それを、FW変更管理表で区分を「新規」として作成する。", _
        10, False, mInk, ppAlignLeft

    gx = cx + 12: gy = 250
    AddBox sld, msoShapeRectangle, gx, gy, 188, 126, mCard, mBorder, 1
    For i = 1 To 5
        AddLineShape sld, gx + i * 188 / 6, gy, gx + i * 188 / 6, gy + 100
    Next i
    AddLineShape sld, gx, gy + 18, gx + 188, gy + 18
    AddLineShape sld, gx, gy + 36, gx + 188, gy + 36
    AddLineShape sld, gx, gy + 84, gx + 188, gy + 84
    AddLineShape sld, gx, gy + 100, gx + 188, gy + 100

    Set shp = AddBox(sld, msoShapeRectangle, gx, gy + 54, 188, 30, _
        mLightTeal, mAccent, 1.25)
    SetShapeText shp, "区分：新規", 12, True, mInk
    Set shp = AddBox(sld, msoShapeRectangle, gx, gy + 100, 188, 26, _
        mLight, mBorder, 1)
    SetShapeText shp, "FW変更管理表", 10.5, True, mInk

    AddText sld, cx + 12, 392, 188, 72, _
        "・命名規則は別資料にある" & vbCrLf & _
        "・資料の場所が分からなければ、その時のリーダーに確認する", _
        10.5, True, mInk, ppAlignLeft
End Sub

Private Sub DrawStep4(ByVal sld As Slide, ByVal cx As Single)
    Dim shp As Shape
    Dim i As Long
    Dim icons(1 To 3) As String
    Dim items(1 To 3) As String
    Dim chips(1 To 4) As String

    AddCard sld, cx, 4, "レビューを受け、" & vbCrLf & "OKでコンフィグ作成"
    AddText sld, cx + 12, 166, 188, 36, _
        "FW変更管理表を作成したら、上位会社にレビューしてもらう", _
        10.5, True, mInk, ppAlignLeft

    icons(1) = "表": icons(2) = "見": icons(3) = "✓"
    items(1) = "FW変更管理表を作成する"
    items(2) = "上位会社にレビューしてもらう"
    items(3) = "OKなら、コンフィグを作成する"
    For i = 1 To 3
        Set shp = AddBox(sld, msoShapeRoundedRectangle, _
            cx + 12, 216 + (i - 1) * 42, 20, 20, mLight, mPrimary, 1)
        SetShapeText shp, icons(i), 10, True, mPrimary
        AddText sld, cx + 40, 214 + (i - 1) * 42, 160, 34, items(i), _
            10.5, True, mInk, ppAlignLeft
    Next i

    chips(1) = "管理表": chips(2) = "レビュー"
    chips(3) = "OK": chips(4) = "コンフィグ"
    For i = 1 To 4
        Set shp = AddBox(sld, msoShapeRoundedRectangle, _
            cx + 12 + (i - 1) * 48, 406, 45, 22, mLight, mBorder, 1)
        SetShapeText shp, chips(i), 8, True, mInk
    Next i

    AddCallout sld, cx + 12, 440, 188, 34, "今回はここまで", 12
End Sub

Private Sub AddCard(ByVal sld As Slide, ByVal cx As Single, _
    ByVal stepNo As Long, ByVal title As String)
    Dim badge As Shape

    AddBox sld, msoShapeRoundedRectangle, cx, 102, 212, 384, _
        mCard, mBorder, 1.25
    Set badge = AddBox(sld, msoShapeRoundedRectangle, cx + 12, 114, 36, 42, _
        mPrimary, -1, 0)
    SetShapeText badge, "Step" & vbCrLf & CStr(stepNo), 17, True, mWhite
    badge.TextFrame.TextRange.Paragraphs(1).Font.Size = 8.5
    AddText sld, cx + 56, 114, 146, 44, title, _
        14, True, mInk, ppAlignLeft
End Sub

Private Sub AddCallout(ByVal sld As Slide, ByVal x As Single, _
    ByVal y As Single, ByVal w As Single, ByVal h As Single, _
    ByVal txt As String, ByVal fontSize As Single)
    Dim shp As Shape
    Set shp = AddBox(sld, msoShapeRoundedRectangle, x, y, w, h, _
        mLight, mBorder, 1)
    SetShapeText shp, txt, fontSize, True, mPrimary
End Sub

Private Function AddBox(ByVal sld As Slide, _
    ByVal shapeType As MsoAutoShapeType, ByVal x As Single, _
    ByVal y As Single, ByVal w As Single, ByVal h As Single, _
    ByVal fillColor As Long, ByVal lineColor As Long, _
    ByVal lineWeight As Single) As Shape
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(shapeType, x, y, w, h)
    If shapeType = msoShapeRoundedRectangle Then
        shp.Adjustments(1) = 0.08
    End If
    If fillColor = -1 Then
        shp.Fill.Visible = msoFalse
    Else
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = fillColor
    End If
    If lineColor = -1 Then
        shp.Line.Visible = msoFalse
    Else
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = lineColor
        shp.Line.Weight = lineWeight
    End If
    shp.Shadow.Visible = msoFalse
    Set AddBox = shp
End Function

Private Sub AddLineShape(ByVal sld As Slide, ByVal x1 As Single, _
    ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single)
    Dim shp As Shape
    Set shp = sld.Shapes.AddLine(x1, y1, x2, y2)
    shp.Line.ForeColor.RGB = mBorder
    shp.Line.Weight = 0.75
    shp.Shadow.Visible = msoFalse
End Sub

Private Function AddText(ByVal sld As Slide, ByVal x As Single, _
    ByVal y As Single, ByVal w As Single, ByVal h As Single, _
    ByVal txt As String, ByVal fontSize As Single, _
    ByVal isBold As Boolean, ByVal foreColor As Long, _
    ByVal textAlign As PpParagraphAlignment) As Shape
    Dim shp As Shape
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoFalse
    With shp.TextFrame
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeNone
        .MarginLeft = 0: .MarginRight = 0
        .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorTop
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = textAlign
        .TextRange.ParagraphFormat.SpaceAfter = 2
        With .TextRange.Font
            .Name = "Yu Gothic UI"
            .NameFarEast = "Yu Gothic UI"
            .Size = fontSize
            .Bold = IIf(isBold, msoTrue, msoFalse)
            .Color.RGB = foreColor
        End With
    End With
    Set AddText = shp
End Function

Private Sub SetShapeText(ByVal shp As Shape, ByVal txt As String, _
    ByVal fontSize As Single, ByVal isBold As Boolean, _
    ByVal foreColor As Long)
    With shp.TextFrame
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeNone
        .MarginLeft = 1: .MarginRight = 1
        .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextRange.ParagraphFormat.SpaceAfter = 0
        With .TextRange.Font
            .Name = "Yu Gothic UI"
            .NameFarEast = "Yu Gothic UI"
            .Size = fontSize
            .Bold = IIf(isBold, msoTrue, msoFalse)
            .Color.RGB = foreColor
        End With
    End With
End Sub
