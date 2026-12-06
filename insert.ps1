$dir  = $PSScriptRoot                    # このスクリプトがあるフォルダ
$text = "追記したい文字列"      # A1 に入れる文字列
$miss = [Type]::Missing

try {
    $excel = New-Object -ComObject Excel.Application
} catch {
    Write-Host "Excelを起動できませんでした。Excelがインストールされているか確認してください。"
    exit 1
}
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false

$done = 0; $skip = 0; $errors = @()
$files = Get-ChildItem $dir -Filter *.xls* | Where-Object { $_.Name -notlike '~$*' }

try {
    foreach ($f in $files) {
        $wb = $null
        try {
            # パスワード付きのファイルで入力待ちにならないよう、ダミーのパスワードを渡してエラーにする
            $wb = $excel.Workbooks.Open($f.FullName, 0, $false, $miss, "dummy", "dummy", $true)
            if ($wb.ReadOnly) { throw "読み取り専用で開かれました（他の人が開いている可能性があります）" }
            $ws = $wb.Worksheets.Item(1)
            if ($ws.Cells.Item(1,1).Value2 -eq $text) {
                $skip++                          # 処理済みなので飛ばす
            } else {
                [void]$ws.Rows.Item(1).Insert()  # 1行目に空行を挿入
                $ws.Cells.Item(1,1).Value2 = $text
                $wb.Save()
                $done++
            }
        } catch {
            $errors += "$($f.Name)：$($_.Exception.Message)"   # 失敗したファイルは保存せずに記録
        } finally {
            if ($wb) { $wb.Close($false) }
        }
    }
} finally {
    $excel.Quit()                        # エラーで止まってもExcelを必ず終了する
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

Write-Host ""
Write-Host "完了：$done 件 / スキップ（処理済み）：$skip 件 / エラー：$($errors.Count) 件"
if ($errors.Count -gt 0) {
    Write-Host "--- エラーになったファイル（変更されていません）---"
    $errors | ForEach-Object { Write-Host $_ }
}
