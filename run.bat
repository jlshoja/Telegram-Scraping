@echo off
chcp 65001 >nul
cd /d "%~dp0"

:menu
echo.
echo  ========================================
echo   Luxbaz WooCommerce Import Builder
echo  ========================================
echo   1. Build import sheet (images required)
echo   2. Build import sheet (allow no images)
echo   0. Exit
echo  ========================================
if not "%~1"=="" (set "opt=%~1" & goto :run)
set /p opt="Select option: "
set "opt=%opt: =%"
if "%opt%"=="" (echo No input, exiting. & exit /b 1)

:run
if "%opt%"=="1" goto :build
if "%opt%"=="2" goto :buildnoimg
if "%opt%"=="0" exit /b 0
echo Invalid option, try again.
if not "%~1"=="" exit /b 1
goto :menu

:build
python build_woocommerce.py
set "rc=%errorlevel%"
goto :end

:buildnoimg
echo Building woocommerce_import.xlsx WITHOUT requiring product images...
python build_woocommerce.py --allow-no-images
set "rc=%errorlevel%"
goto :end

:end
echo.
if not "%~1"=="" exit /b %rc%
if not "%rc%"=="0" echo Build failed with exit code %rc%.
pause
exit /b %rc%
