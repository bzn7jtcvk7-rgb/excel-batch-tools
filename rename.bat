@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
set n=0
set err=0
for /f "delims=" %%f in ('dir /b /on *.xls*') do (
  set "name=%%f"
  if not "!name:~0,2!"=="~$" (
    set /a n+=1
    set num=00!n!
    ren "%%f" "資料名_!num:~-3!%%~xf" || (
      echo 失敗：%%f
      set /a err+=1
    )
  )
)
echo 完了：!n! 件（うち失敗：!err! 件）
pause
