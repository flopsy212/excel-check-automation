# PowerShell 7 + Windows desktop Excel. Tests run in a new, unsaved workbook.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$excel = New-Object -ComObject Excel.Application
try {
    $book = $excel.Workbooks.Add()
    try {
        $components = $book.VBProject.VBComponents
        if ($null -eq $components) {
            throw "Excel で VBA プロジェクトへのアクセスを利用できません。設定は変更せず手動例を使ってください。"
        }
        foreach ($title in @("入力A", "入力B", "比較表", "判定表", "判定者", "名簿")) {
            $sheet = $book.Worksheets.Add()
            $sheet.Name = $title
            $lines = Get-Content -LiteralPath (Join-Path $root "examples/$title.tsv") -Encoding utf8
            $sheet.Range("A1:AY3").NumberFormat = "@"
            for ($r = 0; $r -lt $lines.Count; $r++) {
                $parts = $lines[$r].Split("`t")
                for ($c = 0; $c -lt $parts.Count; $c++) {
                    if ($parts[$c] -ne "") {
                        $sheet.Cells.Item($r + 1, $c + 1).Value2 = $parts[$c]
                    }
                }
            }
        }
        $files = @("①.bas", "②.bas", "③.bas", "④.bas", "⑤.bas", "tests/Checks.vba")
        foreach ($name in $files) {
            $module = $components.Add(1)
            $text = Get-Content -LiteralPath (Join-Path $root $name) -Encoding utf8 -Raw
            $module.CodeModule.AddFromString($text)
        }
        $result = $excel.Run("'" + $book.Name + "'!RunChecks")
        if ($result -notlike "PASS *") { throw "VBA 検証失敗 $result" }
        Write-Output "Excel $($excel.Version)  $result"
    }
    finally {
        $book.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    }
}
finally {
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
