@echo off
chcp 65001 > nul
REM ============================================================
REM  PDF 편집기 exe 만들기  -  이 파일을 더블클릭하면 됩니다
REM  같은 폴더에 pdf_editor.py, pdf_editor.ico 가 있어야 합니다
REM  결과: 같은 폴더의 dist\PDF_Editor.exe
REM ============================================================
cd /d "%~dp0"

echo.
echo [1/4] 파이썬 확인
where py > nul 2>&1
if %errorlevel%==0 (set PY=py -3) else (set PY=python)
%PY% --version
if errorlevel 1 (
    echo 파이썬을 찾지 못했습니다. python.org 에서 설치 후 다시 실행하세요.
    pause
    exit /b 1
)

echo.
echo [2/4] 빌드용 가상환경 만들기 (.venv-build)
if not exist ".venv-build\Scripts\python.exe" %PY% -m venv .venv-build
set VPY=.venv-build\Scripts\python.exe

echo.
echo [3/4] 필요한 패키지 설치 (pymupdf, pyinstaller) - 처음엔 1~2분 걸립니다
%VPY% -m pip install --upgrade pip > nul
%VPY% -m pip install --upgrade pymupdf pyinstaller
if errorlevel 1 (
    echo 패키지 설치에 실패했습니다. 인터넷 연결을 확인하세요.
    pause
    exit /b 1
)

echo.
echo [4/4] exe 만들기 - 1~3분 걸립니다
%VPY% -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name PDF_Editor ^
    --icon pdf_editor.ico ^
    --add-data "pdf_editor.ico;." ^
    pdf_editor.py
if errorlevel 1 (
    echo exe 만들기에 실패했습니다. 위의 오류 메시지를 확인하세요.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo  완료!  dist\PDF_Editor.exe 가 만들어졌습니다.
echo  이 exe 파일 하나만 복사해서 쓰거나 동료에게 주면 됩니다.
echo ============================================================
explorer dist
pause
