@echo off
chcp 65001 >nul
echo.
echo =====================================================
echo  NodoLeads - Build Script
echo  NodoConsultores
echo =====================================================
echo.

REM -- 1. Crear directorio .tmp si no existe
if not exist ".tmp" mkdir .tmp

REM -- 2. Convertir logo a .ico (requiere Pillow instalado)
echo [1/3] Convirtiendo logo a icono .ico...
C:\Python314\python.exe -c "from PIL import Image; img = Image.open('Imagenes/NODO_Consultores_logo.jpg').convert('RGBA'); img.save('.tmp/nodo_icon.ico', format='ICO', sizes=[(16,16),(32,32),(48,48),(64,64),(128,128),(256,256)]); print('  OK: .tmp/nodo_icon.ico generado')"

if %ERRORLEVEL% NEQ 0 (
    echo  [ADVERTENCIA] No se pudo generar el icono. Se usara el logo original.
)

REM -- 3. Instalar dependencias en Python 3.14
echo.
echo [2/3] Verificando dependencias...
C:\Python314\python.exe -m pip install pyinstaller PySide6 Pillow openpyxl --quiet

REM -- 4. Compilar con PyInstaller de Python 3.14 (--onedir, no --onefile)
echo.
echo [3/3] Compilando ejecutable...
C:\Python314\python.exe -m PyInstaller NodoLeads.spec --clean --noconfirm

if %ERRORLEVEL% EQU 0 (
    echo.
    echo =====================================================
    echo  BUILD EXITOSO
    echo  Ejecutable: dist\NodoLeads\NodoLeads.exe
    echo  Distribuir: carpeta completa dist\NodoLeads\
    echo =====================================================
    echo.
    if exist "dist\NodoLeads\NodoLeads.exe" (
        echo Abriendo carpeta dist\NodoLeads...
        explorer dist\NodoLeads
    )
) else (
    echo.
    echo [ERROR] El build fallo. Revisa los mensajes anteriores.
    echo.
)

pause
