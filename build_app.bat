@echo off
echo ==============================================
echo Compilando aplicacion Conciliacion DIAN a .exe
echo ==============================================

cd /d %~dp0

call venv\Scripts\activate.bat

:: Limpiar builds anteriores
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"

:: Ejecutar PyInstaller usando el archivo .spec configurado
pyinstaller --noconfirm "ConciliacionDIAN.spec"

echo ==============================================
echo Compilacion terminada. Revisa la carpeta dist/
echo ==============================================
