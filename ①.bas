Option Explicit

' 入力は読み取り専用。統合済みのブックは誤上書きせず終了する。
Public Sub ProcessSheets()
    On Error GoTo Failed
    Dim count As Long
    count = BuildSummary()
    MsgBox count & " 行を統合しました。入力後は RefreshInputLocks を実行してください。", vbInformation
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Function BuildSummary() As Long
    Dim ws As Worksheet, target As Worksheet
    Dim sources As New Collection, ids As Object
    Dim r As Long, last As Long, dest As Long, key As String
    Dim fields As Variant, col As Variant

    If HasSheet("統合") Then Err.Raise 5, , "統合シートが既にあります。新しい作業用コピーで実行してください。"
    Set ids = CreateObject("Scripting.Dictionary")
    fields = Array(4, 13, 14, 16, 39, 48, 51) ' D, M, N, P, AM, AV, AY

    ' 入力の列位置と重複を先に検証してから出力する。
    For Each ws In ThisWorkbook.Worksheets
        If IsIdHeader(CellText(ws.Cells(1, "P"))) Then
            If CellText(ws.Cells(1, "AM")) <> "部署" Then Err.Raise 5, , ws.Name & " の AM1 に部署が必要です。"
            last = LastDataRow(ws, fields)
            For r = 2 To last
                key = CellText(ws.Cells(r, "P"))
                If Len(key) < 4 Or ids.Exists(key) Then Err.Raise 5, , ws.Name & " P" & r & " の管理IDが短いか重複しています。"
                If CellText(ws.Cells(r, "AM")) = "" Then Err.Raise 5, , ws.Name & " AM" & r & " の部署が空です。"
                For Each col In fields
                    If IsError(ws.Cells(r, col).Value2) Then Err.Raise 5, , ws.Name & " の " & r & " 行にセルエラーがあります。"
                Next col
                ids.Add key, True
            Next r
            If last >= 2 Then sources.Add ws
        End If
    Next ws
    If ids.Count = 0 Then Err.Raise 5, , "対象行がありません。P1 の管理IDと2行目以降を確認してください。"
    If ids.Count >= ThisWorkbook.Worksheets(1).Rows.Count Then Err.Raise 5, , "統合後の行数が上限を超えます。"

    Set target = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    target.Name = "統合"
    Dim headers As Variant, i As Long
    headers = Array("要件番号", "管理ID", "項目", "分類", "内容", _
                    "項目1", "項目2", "項目3", "項目4", "項目5", "採否マーク", _
                    "理由1", "理由2", "理由3", "理由4", "理由5", "採否判定理由", _
                    "元の理由", "元の採否", "関連項目", "判定ランク", "入力可否", _
                    "部署", "担当部署", "判定要否", "行判定")
    For i = 0 To UBound(headers)
        target.Cells(1, i + 1).Value2 = headers(i)
    Next i
    dest = 2
    ' IDの先頭ゼロと文字列を維持する。数式の転記は行わない。
    target.Range("A2:Z" & (ids.Count + 1)).NumberFormat = "@"
    For Each ws In sources
        For r = 2 To LastDataRow(ws, fields)
            With target
                key = CellText(ws.Cells(r, "P"))
                .Cells(dest, "A").Value2 = Left$(key, 4)
                .Cells(dest, "B").Value2 = key
                .Cells(dest, "C").Value2 = CellText(ws.Cells(r, "D"))
                .Cells(dest, "D").Value2 = CellText(ws.Cells(r, "M"))
                .Cells(dest, "E").Value2 = CellText(ws.Cells(r, "N"))
                .Cells(dest, "Q").Value2 = CellText(ws.Cells(r, "AY"))
                .Cells(dest, "R").Value2 = CellText(ws.Cells(r, "AY"))
                .Cells(dest, "S").Value2 = CellText(ws.Cells(r, "AV"))
                .Cells(dest, "W").Value2 = CellText(ws.Cells(r, "AM"))
            End With
            dest = dest + 1
        Next r
    Next ws
    last = dest - 1
    target.Range("A1:Z" & last).Sort Key1:=target.Range("B2"), Order1:=xlAscending, Header:=xlYes
    SetSummaryFormulas target, last
    FormatSummary target, last
    UpdateLocks target, last
    BuildSummary = ids.Count
End Function

Private Sub SetSummaryFormulas(ByVal ws As Worksheet, ByVal last As Long)
    ' 同じ部署では「テスト要」→「全てテスト・確認せず」→「全て該当せず」の順で優先。
    With ws
        .Range("K2:K" & last & ",Y2:Z" & last).NumberFormat = "General"
        .Range("K2:K" & last).FormulaR1C1 = _
            "=IF(COUNTA(RC[-5]:RC[-1])=0,"""",IF(COUNTIF(RC[-5]:RC[-1],""〇"")>0,""〇"",IF(COUNTIF(RC[-5]:RC[-1],""×"")>0,""×"",""-"")))"
        .Range("Z2:Z" & last).FormulaR1C1 = _
            "=IF(RC11=""〇"",""テスト要"",IF(RC11=""×"",""全てテスト・確認せず"",""全て該当せず""))"
        Dim dept As String, flags As String, criterion As String
        dept = "R2C23:R" & last & "C23"
        flags = "R2C26:R" & last & "C26"
        ' 部署名中の * や ? は COUNTIFS のワイルドカードとして扱わない。
        criterion = """=""&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(RC23,""~"",""~~""),""*"",""~*""),""?"",""~?"")"
        .Range("Y2:Y" & last).FormulaR1C1 = _
            "=IF(COUNTIFS(" & dept & "," & criterion & "," & flags & ",""テスト要"")>0,""テスト要""," & _
            "IF(COUNTIFS(" & dept & "," & criterion & "," & flags & ",""全てテスト・確認せず"")>0,""全てテスト・確認せず"",""全て該当せず""))"
        .Calculate
    End With
End Sub

Private Sub FormatSummary(ByVal ws As Worksheet, ByVal last As Long)
    Dim area As Range
    Set area = ws.Range("A1:Z" & last)
    area.Borders.LineStyle = xlContinuous
    area.Borders.Color = RGB(212, 222, 232)
    ws.Range("A1:Z1").Interior.Color = RGB(202, 225, 242)
    ws.Range("A1:Z1").Font.Bold = True
    ws.Range("F1:J1,L1:Q1,T1:U1").Interior.Color = RGB(255, 232, 135)
    ws.Range("A2:Z" & last).FormatConditions.Add(Type:=xlExpression, Formula1:="=$V2=""〇""").Font.Bold = True
    area.AutoFilter
    area.Columns.AutoFit
    ws.Columns("F:J").Group
    ws.Columns("L:P").Group
    ws.Columns("Z").Hidden = True
End Sub

' セル編集のたびに走るイベントは登録しない。入力後に必要な時だけ再判定する。
Public Sub RefreshInputLocks()
    On Error GoTo Failed
    Dim ws As Worksheet
    Set ws = GetSheet("統合")
    If CellText(ws.Range("K1")) <> "採否マーク" Or CellText(ws.Range("Z1")) <> "行判定" Then _
        Err.Raise 5, , "このマクロが作成した統合シートを使ってください。"
    UpdateLocks ws, LastDataRow(ws, Array(2))
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub UpdateLocks(ByVal ws As Worksheet, ByVal last As Long)
    Dim complete As Boolean
    ws.Calculate
    complete = (Application.CountBlank(ws.Range("Q2:Q" & last)) = 0 And _
                Application.CountBlank(ws.Range("K2:K" & last)) = 0)
    ' 作成したシートの誤入力防止用。パスワード付き保護は解除しない。
    If ws.ProtectContents Then ws.Unprotect Password:=""
    ws.Range("A2:Z" & last).Locked = True
    ws.Range("F2:J" & last & ",L2:Q" & last & ",T2:U" & last).Locked = False
    ws.Range("V2:V" & last & ",X2:X" & last).Locked = Not complete
    ws.Protect UserInterfaceOnly:=True, AllowFiltering:=True
End Sub
