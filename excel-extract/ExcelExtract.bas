Option Explicit

' ============================================================
' Excel抽出ツール
' 指定シートの「項目の列」を上から走査し、値がある行について、
' 指定した列の値をテキストファイルに出力する。
' データが始まった後、項目の列が空の行が出たら読み終わる。
' ============================================================

' ===== 設定（変えるのはここだけ）=====
Private Const SHEET_NAME As String = "Sheet1"   ' シート名
Private Const ITEM_COL As Long = 2              ' 項目の列（2 = B列）※空行の判定に使う列

' 抽出する列：カンマ区切りで列番号を並べる（A列=1, B列=2, C列=3 ...）
' 増やす時は番号を追加、減らす時は番号を消す
Private Const TARGET_COLS As String = "2,3,4"
' =====================================

Public Sub ExtractToText()
    Dim filePath As Variant
    filePath = Application.GetOpenFilename( _
        FileFilter:="Excelファイル (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", _
        Title:="抽出するExcelファイルを選んでください")
    If VarType(filePath) = vbBoolean Then
        MsgBox "キャンセルしました"
        Exit Sub
    End If

    Dim wb As Workbook
    Set wb = Workbooks.Open(Filename:=CStr(filePath), ReadOnly:=True)

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "シート「" & SHEET_NAME & "」が見つかりません"
        wb.Close SaveChanges:=False
        Exit Sub
    End If

    Dim cols() As String
    cols = Split(TARGET_COLS, ",")

    Dim basePath As String
    basePath = Left$(CStr(filePath), InStrRev(CStr(filePath), ".") - 1)
    Dim outPath As String
    outPath = basePath & "_抽出.txt"

    Dim fnum As Integer
    fnum = FreeFile
    Open outPath For Output As #fnum

    Dim r As Long
    Dim started As Boolean
    Dim cnt As Long
    Dim itemVal As String
    Dim line As String
    Dim i As Long

    started = False
    cnt = 0
    r = 1
    Do While r <= 1048576
        itemVal = Trim$(ws.Cells(r, ITEM_COL).Text & "")
        If itemVal = "" Then
            If started Then Exit Do     ' データ開始後の空行で終了
            ' データが始まる前の空行は読み飛ばす
        Else
            started = True
            line = r & " | "
            For i = LBound(cols) To UBound(cols)
                If i > LBound(cols) Then line = line & " | "
                line = line & Trim$(ws.Cells(r, CLng(cols(i))).Text & "")
            Next i
            Print #fnum, line
            cnt = cnt + 1
        End If
        r = r + 1
    Loop

    Close #fnum
    wb.Close SaveChanges:=False

    MsgBox cnt & " 行を出力しました：" & vbCrLf & outPath
End Sub
