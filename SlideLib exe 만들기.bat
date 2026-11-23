@echo off
chcp 65001 >nul
rem SlideLib 을 exe 파일 하나로 묶는다 (PyInstaller). 결과: dist\SlideLib.exe
rem 빌드 중간 파일은 임시 폴더에 둔다. exe 는 실행할 때 옆에 있는 slidelib_config.json 을 읽는다 (없으면 첫 실행 마법사)
setlocal
set "ROOT=%~dp0"
rem Python 을 찾는 차례: 이 폴더의 .venv → C:\PY_venvs\PPT_Slide_Lib (가상 환경) → PATH 의 python
rem 가상 환경에서 만들어야 exe 에 이 프로그램이 쓰는 것만 담긴다 (PC 에 깔린 다른 큰 패키지가 딸려 들어가지 않는다)
set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=C:\PY_venvs\PPT_Slide_Lib\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
set "WORK=%TEMP%\slidelib_build"

"%PY%" -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo PyInstaller 를 설치합니다...
    "%PY%" -m pip install --upgrade pyinstaller
    if errorlevel 1 goto fail
)

echo SlideLib.exe 를 만듭니다. 몇 분 걸립니다...
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed --name SlideLib ^
    --icon "%ROOT%SlideLib.ico" ^
    --add-data "%ROOT%SlideLib.ico;." ^
    --paths "%ROOT%." ^
    --exclude-module torch --exclude-module torchvision --exclude-module torchaudio ^
    --exclude-module scipy --exclude-module sympy --exclude-module pandas --exclude-module matplotlib ^
    --distpath "%ROOT%dist" --workpath "%WORK%" --specpath "%WORK%" ^
    "%ROOT%slidelib_app.py"
if errorlevel 1 goto fail

echo.
echo 만들었습니다: %ROOT%dist\SlideLib.exe
echo 처음 실행하면 첫 실행 마법사가 뜹니다. 지금 쓰는 설정을 그대로 쓰려면 slidelib_config.json 을 exe 옆에 복사하세요.
pause
exit /b 0

:fail
echo.
echo 만들지 못했습니다. 위의 메시지를 확인하세요.
pause
exit /b 1
