@echo off
rem ダブルクリックで「曲の終了時間メモ」を起動する（Windows 用）
cd /d "%~dp0"

set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY (
  where python >nul 2>nul && set PY=python
)
if not defined PY (
  echo Python が見つかりません。
  echo 次のページから Python をインストールしてください：
  echo   https://www.python.org/downloads/
  echo インストールの最初の画面で「Add python.exe to PATH」に必ずチェックを入れてください。
  echo インストールが終わったら、もう一度この start.bat をダブルクリックしてください。
  pause
  exit /b 1
)
%PY% -c "import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>nul
if errorlevel 1 (
  echo Python が古いか、正しく動いていません。
  echo https://www.python.org/downloads/ から新しい Python を入れ直してください。
  pause
  exit /b 1
)

where git >nul 2>nul
if errorlevel 1 (
  echo git が見つからないので、最新版の取り込みはせずに起動します。
  echo 入れるには https://git-scm.com/download/win からインストールしてください。
  echo.
)

%PY% server.py
if errorlevel 1 pause
