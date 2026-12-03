@echo off
chcp 932 > nul
echo ===================================================
echo   KanoAyuOffice (v6.2) アンインストール・リセット
echo ===================================================
echo.
echo KanoAyuOffice の配置ファイル、ショートカット、ファイル関連付け、
echo および設定・バージョン履歴・アドインキャッシュを削除・リセットします。
echo.
set /p CONFIRM=処理を続行しますか？ (Y/N): 
if /i not "%CONFIRM%"=="Y" (
    echo 中止しました。
    pause
    exit /b 0
)
echo.
echo 1. アプリケーション本体の削除中...
if exist "C:\Program Files\KanoAyuOffice\" (
    rd /s /q "C:\Program Files\KanoAyuOffice"
    echo   -^> C:\Program Files\KanoAyuOffice を削除しました。
) else (
    echo   -^> C:\Program Files\KanoAyuOffice は存在しません。
)
echo.
echo 2. スタートメニューのショートカット削除中...
set "TOOLS_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\かのあゆTools"
if exist "%TOOLS_DIR%\KanoAyuOffice Suite.lnk" del /f /q "%TOOLS_DIR%\KanoAyuOffice Suite.lnk"
if exist "%TOOLS_DIR%\KanoAyu Word.lnk" del /f /q "%TOOLS_DIR%\KanoAyu Word.lnk"
if exist "%TOOLS_DIR%\KanoAyu Excel.lnk" del /f /q "%TOOLS_DIR%\KanoAyu Excel.lnk"
if exist "%TOOLS_DIR%\KanoAyu PowerPoint.lnk" del /f /q "%TOOLS_DIR%\KanoAyu PowerPoint.lnk"
echo   -^> スタートメニューのショートカットを削除しました。
echo.
echo 3. ファイル関連付けレジストリ (HKCU) のクリーンアップ中...
reg delete "HKCU\Software\Classes\KanoAyuOffice.Document" /f >nul 2>&1
reg delete "HKCU\Software\Classes\KanoAyuOffice.Workbook" /f >nul 2>&1
reg delete "HKCU\Software\Classes\KanoAyuOffice.Presentation" /f >nul 2>&1
reg delete "HKCU\Software\KanoAyuOffice" /f >nul 2>&1
reg delete "HKCU\Software\RegisteredApplications" /v "KanoAyuOffice" /f >nul 2>&1
echo   -^> ユーザー単位のファイル関連付け登録を解除しました。
echo.
echo 4. ユーザー設定・バージョン履歴・WebView2キャッシュの削除中...
if exist "%APPDATA%\KanoAyuOffice\" (
    rd /s /q "%APPDATA%\KanoAyuOffice"
    echo   -^> %APPDATA%\KanoAyuOffice を削除しました。
) else (
    echo   -^> %APPDATA%\KanoAyuOffice は存在しません。
)
if exist "%LOCALAPPDATA%\KanoAyuOffice\" (
    rd /s /q "%LOCALAPPDATA%\KanoAyuOffice"
    echo   -^> %LOCALAPPDATA%\KanoAyuOffice を削除しました。
) else (
    echo   -^> %LOCALAPPDATA%\KanoAyuOffice は存在しません。
)
echo.
echo ===================================================
echo   アンインストールおよび設定リセットが完了しました！
echo ===================================================
pause