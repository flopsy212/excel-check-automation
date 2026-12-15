Option Explicit

Public Sub compareTasks_decisionFlag()
    On Error GoTo Failed
    Dim other As Worksheet
    Set other = PickSheet("部署別の判定表")
    If other Is Nothing Then Exit Sub
    ShowResult CompareDecisions(other.Name)
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

' 統合表は部署ごとに複数行、比較先は部署ごとに1行。
Public Function CompareDecisions(ByVal otherName As String) As Long
    Dim sourceWs As Worksheet, other As Worksheet, byDept As Object, seen As Object
    Dim d As Long, flag As Long, r As Long, dept As Variant
    Dim issues As New Collection, x As Range, y As Range
    Set sourceWs = GetSheet("統合")
    Set other = GetSheet(otherName)
    If sourceWs Is other Then Err.Raise 5, , "統合以外の判定表を選んでください。"
    d = HeaderColumn(sourceWs, "部署")
    flag = HeaderColumn(sourceWs, "判定要否")
    If CellText(other.Cells(1, "A")) <> "部署" Or CellText(other.Cells(1, "C")) <> "判定要否" Then _
        Err.Raise 5, , "比較先のA1は部署、C1は判定要否にしてください。"

    Set byDept = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    For r = 2 To LastDataRow(other, Array(1, 3))
        dept = CellText(other.Cells(r, 1))
        If dept = "" Or byDept.Exists(dept) Then Err.Raise 5, , "比較先の部署が空欄または重複しています。"
        byDept.Add dept, r
    Next r
    sourceWs.Calculate
    For r = 2 To LastDataRow(sourceWs, Array(1, d, flag))
        dept = CellText(sourceWs.Cells(r, d))
        If dept = "" Then Err.Raise 5, , "統合の部署が空欄です。"
        seen(dept) = True
        If Not byDept.Exists(dept) Then
            issues.Add "統合 " & r & " 行の部署 " & dept & " が比較先にありません。"
            MarkDifference sourceWs.Cells(r, d)
        Else
            Set x = sourceWs.Cells(r, flag)
            Set y = other.Cells(byDept(dept), 3)
            If CellText(x) <> CellText(y) Then
                issues.Add "部署 " & dept & " 統合 " & r & " 行 / 比較先 " & y.Row & " 行 [" & CellText(x) & "] / [" & CellText(y) & "]"
                MarkDifference x
                MarkDifference y
            End If
        End If
    Next r
    For Each dept In byDept.Keys
        If Not seen.Exists(dept) Then
            issues.Add "比較先 " & byDept(dept) & " 行の部署 " & dept & " が統合にありません。"
            MarkDifference other.Cells(byDept(dept), 1)
        End If
    Next dept
    If seen.Count = 0 And byDept.Count = 0 Then Err.Raise 5, , "対象データがありません。"
    CompareDecisions = ReportIssues(issues, "不一致行（判定要否）")
End Function
