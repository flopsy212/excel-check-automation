Option Explicit

' ②と同じ管理ID照合。④は背景色を問わず比較し、両方空欄なら一致。
Public Sub compareTasksColumns()
    On Error GoTo Failed
    Dim sourceWs As Worksheet, other As Worksheet
    Set sourceWs = GetSheet("統合")
    Set other = PickSheet("任意列の比較先")
    If other Is Nothing Then Exit Sub
    PickAndCompare sourceWs, other, False
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
