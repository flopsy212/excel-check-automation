Option Explicit

' ②と④は同じ管理IDで行を対応付ける。②だけに色と空欄の特別ルールを適用する。
Public Sub checkMacro()
    On Error GoTo Failed
    Dim sourceWs As Worksheet, other As Worksheet
    Set sourceWs = PickSheet("比較元")
    If sourceWs Is Nothing Then Exit Sub
    Set other = PickSheet("比較先")
    If other Is Nothing Then Exit Sub
    PickAndCompare sourceWs, other, True
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Public Sub PickAndCompare(ByVal sourceWs As Worksheet, ByVal other As Worksheet, ByVal strictRules As Boolean)
    Dim a As Long, b As Long, count As Long
    a = PickColumn(sourceWs)
    If a = 0 Then Exit Sub
    b = PickColumn(other)
    If b = 0 Then Exit Sub
    count = CompareById(sourceWs.Name, other.Name, a, b, strictRules)
    ShowResult count
End Sub

Public Function CompareById(ByVal baseName As String, ByVal otherName As String, _
                            ByVal a As Long, ByVal b As Long, ByVal strictRules As Boolean) As Long
    Dim sourceWs As Worksheet, other As Worksheet, leftRows As Object, rightRows As Object
    Dim prefix As String, key As Variant, title As String, issues As New Collection
    Dim x As Range, y As Range, detail As String
    Set sourceWs = GetSheet(baseName)
    Set other = GetSheet(otherName)
    If sourceWs Is other Then Err.Raise 5, , "異なるシートを選んでください。"
    If a < 1 Or a > sourceWs.Columns.Count Or b < 1 Or b > other.Columns.Count Then Err.Raise 5, , "列番号が範囲外です。"
    prefix = Left$(CellText(other.Cells(2, HeaderColumn(other, "管理ID"))), 4)
    If Len(prefix) <> 4 Then Err.Raise 5, , "比較先の2行目に4文字以上の管理IDが必要です。"
    Set leftRows = IdRows(sourceWs, prefix, a, False)
    Set rightRows = IdRows(other, prefix, b, True)
    If strictRules Then
        title = "不一致行(チェックマクロ)"
    Else
        title = "不一致行(任意列の最終チェック)"
    End If

    For Each key In leftRows.Keys
        Set x = sourceWs.Cells(leftRows(key), a)
        If Not rightRows.Exists(key) Then
            issues.Add "管理ID " & key & " が比較先にありません。比較元 " & x.Row & " 行"
            MarkDifference x
        Else
            Set y = other.Cells(rightRows(key), b)
            If Not (strictRules And (SkipFill(x) Or SkipFill(y))) Then
                detail = ""
                If strictRules And CellText(x) = "" And CellText(y) = "" Then
                    detail = "両方空白です。"
                ElseIf CellText(x) <> CellText(y) Then
                    detail = "値の差 [" & CellText(x) & "] / [" & CellText(y) & "]"
                End If
                If detail <> "" Then
                    issues.Add "管理ID " & key & " 比較元 " & x.Row & " 行 / 比較先 " & y.Row & " 行 " & detail
                    MarkDifference x
                    MarkDifference y
                End If
            End If
        End If
    Next key
    For Each key In rightRows.Keys
        If Not leftRows.Exists(key) Then
            issues.Add "管理ID " & key & " が比較元にありません。比較先 " & rightRows(key) & " 行"
            MarkDifference other.Cells(rightRows(key), b)
        End If
    Next key
    CompareById = ReportIssues(issues, title)
End Function

Private Function IdRows(ByVal ws As Worksheet, ByVal prefix As String, ByVal valueCol As Long, _
                        ByVal oneGroup As Boolean) As Object
    Dim idCol As Long, r As Long, key As String, idMap As Object
    Set idMap = CreateObject("Scripting.Dictionary")
    idCol = HeaderColumn(ws, "管理ID")
    For r = 2 To LastDataRow(ws, Array(idCol, valueCol))
        key = CellText(ws.Cells(r, idCol))
        If Len(key) < 4 Then Err.Raise 5, , ws.Name & " の " & r & " 行で管理IDが不足しています。"
        If Left$(key, 4) = prefix Then
            If idMap.Exists(key) Then Err.Raise 5, , ws.Name & " の管理IDが重複しています。"
            If IsError(ws.Cells(r, valueCol).Value2) Then Err.Raise 5, , ws.Name & " の比較列にエラーがあります。"
            idMap.Add key, r
        ElseIf oneGroup Then
            Err.Raise 5, , "比較先は管理IDの先頭4文字をそろえてください。"
        End If
    Next r
    Set IdRows = idMap
End Function

Private Function SkipFill(ByVal cell As Range) As Boolean
    Select Case cell.Interior.Color
        Case RGB(169, 169, 169), RGB(166, 166, 166), RGB(0, 0, 0)
            SkipFill = True
    End Select
End Function

' ここからは各モジュール共通の入出力処理。
Public Function HasSheet(ByVal title As String) As Boolean
    Dim item As Object
    For Each item In ThisWorkbook.Sheets
        If StrComp(item.Name, title, vbTextCompare) = 0 Then
            HasSheet = True
            Exit Function
        End If
    Next item
End Function

Public Function GetSheet(ByVal title As String) As Worksheet
    If Not HasSheet(title) Then Err.Raise 5, , "「" & title & "」シートがありません。"
    Set GetSheet = ThisWorkbook.Worksheets(title)
End Function

Public Function PickSheet(ByVal purpose As String) As Worksheet
    Dim i As Long, menu As String, selected As Variant
    menu = purpose & "のシート番号を入力してください。" & vbCrLf
    For i = 1 To ThisWorkbook.Worksheets.Count
        menu = menu & i & ". " & ThisWorkbook.Worksheets(i).Name & vbCrLf
    Next i
    selected = InputBox(menu)
    If selected = "" Then Exit Function
    If Not IsNumeric(selected) Then Err.Raise 5, , "番号を入力してください。"
    If CDbl(selected) <> Fix(CDbl(selected)) Or CDbl(selected) < 1 Or _
        CDbl(selected) > ThisWorkbook.Worksheets.Count Then Err.Raise 5, , "一覧の番号を入力してください。"
    Set PickSheet = ThisWorkbook.Worksheets(CLng(selected))
End Function

Private Function PickColumn(ByVal ws As Worksheet) As Long
    Dim picked As Range
    ws.Activate
    ' キャンセル時は Range ではなく False が返る。
    On Error Resume Next
    Set picked = Application.InputBox(ws.Name & " の比較する列内のセルを1つ選んでください。", Type:=8)
    On Error GoTo 0
    If picked Is Nothing Then Exit Function
    If Not (picked.Worksheet Is ws) Or picked.Areas.Count <> 1 Or picked.Columns.Count <> 1 Then _
        Err.Raise 5, , ws.Name & " の1列を選んでください。"
    PickColumn = picked.Column
End Function

Public Function CellText(ByVal cell As Range) As String
    If IsError(cell.Value2) Then Err.Raise 5, , cell.Parent.Name & " " & cell.Address & " にセルエラーがあります。"
    CellText = Trim$(CStr(cell.Value2))
End Function

Public Function IsIdHeader(ByVal heading As String) As Boolean
    IsIdHeader = (heading = "管理ID" Or heading = "管理ID.")
End Function

Public Function HeaderColumn(ByVal ws As Worksheet, ByVal heading As String) As Long
    Dim col As Long, found As String
    For col = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        found = CellText(ws.Cells(1, col))
        If found = heading Or (heading = "管理ID" And IsIdHeader(found)) Then
            If HeaderColumn > 0 Then Err.Raise 5, , ws.Name & " の見出し「" & heading & "」が重複しています。"
            HeaderColumn = col
        End If
    Next col
    If HeaderColumn = 0 Then Err.Raise 5, , ws.Name & " に見出し「" & heading & "」が必要です。"
End Function

Public Function LastDataRow(ByVal ws As Worksheet, ByVal fields As Variant) As Long
    Dim col As Variant, last As Long
    For Each col In fields
        last = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
        If last > LastDataRow Then LastDataRow = last
    Next col
End Function

Public Sub MarkDifference(ByVal cell As Range)
    ' 再度開いた保護シートには無理に書き込まず、一覧への出力を優先する。
    If Not cell.Parent.ProtectContents Or cell.Parent.ProtectionMode Then cell.Interior.Color = RGB(255, 0, 0)
End Sub

Public Function ReportIssues(ByVal issues As Collection, ByVal title As String) As Long
    Dim resultWs As Worksheet, resultName As String, i As Long
    If issues.Count = 0 Then Exit Function
    resultName = title
    i = 1
    Do While HasSheet(resultName)
        i = i + 1
        resultName = title & "_" & i
    Loop
    Set resultWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    resultWs.Name = resultName
    resultWs.Cells(1, 1).Value2 = "不一致行の詳細"
    resultWs.Cells(1, 1).Font.Bold = True
    resultWs.Columns(1).ColumnWidth = 85
    resultWs.Range("A2:A" & (issues.Count + 1)).NumberFormat = "@"
    For i = 1 To issues.Count
        resultWs.Cells(i + 1, 1).Value2 = issues(i)
    Next i
    resultWs.UsedRange.WrapText = True
    resultWs.UsedRange.Rows.AutoFit
    ReportIssues = issues.Count
End Function

Public Sub ShowResult(ByVal count As Long)
    If count = 0 Then
        MsgBox "比較対象に不一致はありません。", vbInformation
    Else
        MsgBox count & " 件の差異を「" & ThisWorkbook.ActiveSheet.Name & "」に出力しました。", vbExclamation
    End If
End Sub
