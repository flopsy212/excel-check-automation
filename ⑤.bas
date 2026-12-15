Option Explicit

Public Sub Lastcheckfiles_macrosheet()
    On Error GoTo Failed
    Dim other As Worksheet
    Set other = PickSheet("判定者の比較先")
    If other Is Nothing Then Exit Sub
    ShowResult CompareContacts(other.Name)
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

' 判定者の行順を維持し、片側にしかない末尾行も出力する。
Public Function CompareContacts(ByVal otherName As String) As Long
    Dim sourceWs As Worksheet, other As Worksheet, issues As New Collection
    Dim roleCol As Long, contactCol As Long, lastA As Long, lastB As Long, r As Long
    Dim roleA As String, roleB As String, contactA As String, contactB As String
    Set sourceWs = GetSheet("判定者")
    Set other = GetSheet(otherName)
    If sourceWs Is other Then Err.Raise 5, , "判定者以外のシートを選んでください。"
    If CellText(sourceWs.Cells(1, "A")) <> "役割" Or CellText(sourceWs.Cells(1, "B")) <> "連絡先" Then _
        Err.Raise 5, , "判定者のA1は役割、B1は連絡先にしてください。"
    roleCol = HeaderColumn(other, "役割")
    contactCol = HeaderColumn(other, "連絡先")
    lastA = LastDataRow(sourceWs, Array(1, 2))
    lastB = LastDataRow(other, Array(roleCol, contactCol))
    If lastA = 1 And lastB = 1 Then Err.Raise 5, , "対象データがありません。"

    For r = 2 To Application.Max(lastA, lastB)
        roleA = CellText(sourceWs.Cells(r, 1))
        contactA = CellText(sourceWs.Cells(r, 2))
        roleB = CellText(other.Cells(r, roleCol))
        contactB = CellText(other.Cells(r, contactCol))
        ' 連絡先の値は結果シートに複製せず、確認が必要な列を記録する。
        If r > lastA Then
            issues.Add r & " 行 判定者に行がありません。"
        ElseIf r > lastB Then
            issues.Add r & " 行 比較先に行がありません。"
        ElseIf roleA <> roleB Or contactA <> contactB Then
            issues.Add r & " 行 不一致 " & IIf(roleA <> roleB, "役割 ", "") & IIf(contactA <> contactB, "連絡先", "")
        End If
    Next r
    CompareContacts = ReportIssues(issues, "不一致行（最終チェック）")
End Function
