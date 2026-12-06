$dir  = $PSScriptRoot   # このスクリプトがあるフォルダ
$miss = [Type]::Missing

try {
    $excel = New-Object -ComObject Excel.Application
} catch {
    Write-Host "Excelを起動できませんでした。Excelがインストールされているか確認してください。"
    exit 1
}
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false

$count = 0; $errors = @()
$files = Get-ChildItem $dir -Filter *.xls* | Where-Object { $_.Name -notlike '~$*' }

try {
    foreach ($f in $files) {
        $wb = $null
        try {
            # 読み取り専用で開く（パスワード付きは入力待ちにせずエラーにする）
            $wb  = $excel.Workbooks.Open($f.FullName, 0, $true, $miss, "dummy", "dummy", $true)
            $pdf = [IO.Path]::ChangeExtension($f.FullName, "pdf")
            $wb.ExportAsFixedFormat(0, $pdf)      # 同じ名前でPDFを出力
            $count++
        } catch {
            $errors += "$($f.Name)：$($_.Exception.Message)"
        } finally {
            if ($wb) { $wb.Close($false) }
        }
    }
} finally {
    $excel.Quit()                        # エラーで止まってもExcelを必ず終了する
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

Write-Host ""
Write-Host "完了：$count 件 / エラー：$($errors.Count) 件"
if ($errors.Count -gt 0) {
    Write-Host "--- PDFにできなかったファイル ---"
    $errors | ForEach-Object { Write-Host $_ }
}
