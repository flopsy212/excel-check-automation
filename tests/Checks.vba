Option Explicit

Private passed As Long
Private stage As String

Private Sub Verify(ByVal condition As Boolean, ByVal description As String)
    If Not condition Then Err.Raise 5, , description
    passed = passed + 1
End Sub

Public Function RunChecks() As String
    On Error GoTo Failed
    Dim sampleA As Worksheet, sampleB As Worksheet, summary As Worksheet
    Dim marks As Worksheet, decisions As Worksheet, people As Worksheet, shadow As Worksheet
    Dim n As Long, blocked As Boolean
    stage = "入力"
    Set sampleA = GetSheet("入力A")
    Set sampleB = GetSheet("入力B")

    stage = "① 統合"
    sampleB.Range("AM2").ClearContents
    On Error Resume Next
    n = BuildSummary()
    blocked = (Err.Number <> 0)
    On Error GoTo Failed
    Verify blocked And Not HasSheet("統合"), "部署の空欄の拒否"
    sampleB.Range("AM2").Value2 = "制作"
    sampleB.Range("P2").Value2 = "A001-02"
    On Error Resume Next
    n = BuildSummary()
    blocked = (Err.Number <> 0)
    On Error GoTo Failed
    Verify blocked And Not HasSheet("統合"), "重複するIDの拒否"
    sampleB.Range("P2").Value2 = "B002-01"
    n = BuildSummary()
    Verify n = 3, "統合件数"
    Set summary = GetSheet("統合")
    Verify summary.Range("B2").Value2 = "A001-01" And summary.Range("C2").Value2 = "赤", "IDと項目のソート"
    Verify sampleA.Range("P2").Value2 = "A001-02" And sampleA.Range("N3").Value2 = "花", "原表の保持"
    Verify summary.Range("A4").Value2 = "B002" And summary.Range("S4").Value2 = "×", "接頭辞と採否"
    Verify summary.ProtectContents And summary.Range("V2").Locked And Not summary.Range("F2").Locked, "初期ロック"
    Verify summary.Range("K2").Value2 = "" And summary.Range("Y2").Value2 = "全て該当せず", "空欄時"
    summary.Range("F2").Value2 = "〇"
    summary.Range("G2").Value2 = "×"
    summary.Range("F3:F4").Value2 = "×"
    RefreshInputLocks
    Verify summary.Range("K2").Value2 = "〇" And summary.Range("K3").Value2 = "×", "採否優先順"
    Verify summary.Range("Y3").Value2 = "テスト要" And summary.Range("Y4").Value2 = "全てテスト・確認せず", "部署単位の判定"
    Verify Not summary.Range("V2").Locked And Not summary.Range("X3").Locked, "入力後のロック"
    On Error Resume Next
    n = BuildSummary()
    blocked = (Err.Number <> 0)
    On Error GoTo Failed
    Verify blocked And summary.Range("F2").Value2 = "〇", "統合の上書き防止"

    stage = "②④ 管理ID"
    Set marks = GetSheet("比較表")
    n = CompareById("統合", "比較表", 11, 2, True)
    Verify n = 1 And HasSheet("不一致行(チェックマクロ)"), "逆順のID照合"
    Verify marks.Range("B2").Interior.Color = RGB(255, 0, 0) And summary.Range("K3").Interior.Color = RGB(255, 0, 0), "両セル赤"
    Verify GetSheet("不一致行(チェックマクロ)").Range("A2").Value2 = "管理ID A001-02 比較元 3 行 / 比較先 2 行 値の差 [×] / [〇]", "比較結果の記録"
    marks.Range("B2").Interior.Color = RGB(169, 169, 169)
    n = CompareById("統合", "比較表", 11, 2, True)
    Verify n = 0, "② 灰色の除外"
    n = CompareById("統合", "比較表", 11, 2, False)
    Verify n = 1 And HasSheet("不一致行(任意列の最終チェック)"), "④ 灰色も比較"
    n = CompareById("統合", "比較表", 12, 3, True)
    Verify n = 2 And HasSheet("不一致行(チェックマクロ)_2"), "② 両方空欄と結果の連番"
    n = CompareById("統合", "比較表", 12, 3, False)
    Verify n = 0, "④ 両方空欄"
    marks.Range("A3").Value2 = "A001-03"
    n = CompareById("統合", "比較表", 12, 3, False)
    Verify n = 2, "片側だけのID"
    marks.Range("A3").Value2 = "A001-02"
    On Error Resume Next
    n = CompareById("統合", "比較表", 12, 3, False)
    blocked = (Err.Number <> 0)
    On Error GoTo Failed
    Verify blocked, "照合先の重複ID"
    marks.Range("A1").Value2 = "不明"
    On Error Resume Next
    n = CompareById("統合", "比較表", 12, 3, False)
    blocked = (Err.Number <> 0)
    On Error GoTo Failed
    Verify blocked, "必須見出しなし"

    stage = "③ 部署別"
    Set decisions = GetSheet("判定表")
    n = CompareDecisions("判定表")
    Verify n = 1 And HasSheet("不一致行（判定要否）"), "判定要否の違い"
    decisions.Range("C2").Value2 = "全てテスト・確認せず"
    n = CompareDecisions("判定表")
    Verify n = 0, "一致"
    decisions.Range("A2").Value2 = "別部署"
    n = CompareDecisions("判定表")
    Verify n = 2, "片側だけの部署"

    stage = "⑤ 役割・連絡先"
    Set people = GetSheet("判定者")
    Set shadow = GetSheet("名簿")
    n = CompareContacts("名簿")
    Verify n = 1 And HasSheet("不一致行（最終チェック）"), "連絡先の違い"
    Verify InStr(GetSheet("不一致行（最終チェック）").Range("A2").Value2, "BOX-") = 0, "連絡先の値を出力しない"
    shadow.Range("B3:C3").ClearContents
    n = CompareContacts("名簿")
    Verify n = 1, "行数違い"
    stage = "部署名の記号と文字列の保護"
    summary.Range("W4").Value2 = "*"
    summary.Calculate
    Verify summary.Range("Y4").Value2 = "全てテスト・確認せず", "ワイルドカードを文字として扱う"
    Verify summary.Range("Z2").EntireColumn.Hidden, "行判定の非表示"
    Verify summary.Range("Q2").Value2 = "確認" And summary.Range("R2").Value2 = "確認", "理由の転記"
    summary.Range("Q2").ClearContents
    RefreshInputLocks
    Verify summary.Range("V2").Locked And summary.Range("X4").Locked, "入力の取り消し後の再ロック"
    RunChecks = "PASS " & passed & " assertions"
    Exit Function
Failed:
    RunChecks = stage & " / " & Err.Number & " / " & Err.Description & " / " & passed & " passed"
End Function
