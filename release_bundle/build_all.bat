@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
pushd "%SCRIPT_DIR%"

echo [1/4] Cleaning previous build artifacts...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

echo [2/4] Ensuring PyInstaller is installed...
python -m pip install pyinstaller || goto :error

echo [3/4] Installing runtime dependencies...
python -m pip install -r requirements.txt || goto :error

echo [4/4] Building single GUI executable...
python -m PyInstaller --noconfirm msg2md-gui.spec || goto :error

echo.
echo Build complete.
echo Output folder: %SCRIPT_DIR%dist
dir /b dist
popd
exit /b 0

:error
echo.
echo Build failed.
popd
exit /b 1
