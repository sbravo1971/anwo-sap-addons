@echo off
setlocal

REM =====================================================
REM CONFIGURACION
REM =====================================================

set "RUTA_REPO=T:\Software\Desarrollos\ProyectosSAP\Add-On"
set "URL_GITHUB=https://github.com/sbravo1971/anwo-sap-addons.git

REM =====================================================
REM VALIDACIONES
REM =====================================================

echo.
echo ============================================
echo Inicializando repositorio Git Add-On SAP
echo ============================================
echo.

cd /d "%RUTA_REPO%"

if errorlevel 1 (
    echo ERROR: No se pudo acceder a la ruta:
    echo %RUTA_REPO%
    pause
    exit /b 1
)

git --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Git no esta instalado o no esta en el PATH.
    pause
    exit /b 1
)

REM =====================================================
REM INICIALIZAR GIT
REM =====================================================

if not exist ".git" (
    echo Inicializando repositorio Git...
    git init
) else (
    echo El repositorio Git ya existe.
)

REM =====================================================
REM CONFIGURAR RAMA MAIN
REM =====================================================

echo.
echo Configurando rama main...
git branch -M main

REM =====================================================
REM AGREGAR ARCHIVOS
REM =====================================================

echo.
echo Agregando archivos al repositorio...
git add .

echo.
echo Creando commit inicial...
git commit -m "Carga inicial de add-ons SAP por area"

REM =====================================================
REM CONFIGURAR REMOTO
REM =====================================================

echo.
echo Configurando remoto de GitHub...

git remote get-url origin >nul 2>&1
if errorlevel 1 (
    git remote add origin "%URL_GITHUB%"
) else (
    git remote set-url origin "%URL_GITHUB%"
)

REM =====================================================
REM SUBIR RAMA MAIN
REM =====================================================

echo.
echo Subiendo rama main a GitHub...
git push -u origin main

REM =====================================================
REM CREAR RAMA DEVELOP
REM =====================================================

echo.
echo Creando rama develop...
git checkout -b develop

echo.
echo Subiendo rama develop a GitHub...
git push -u origin develop

echo.
echo ============================================
echo PROCESO FINALIZADO CORRECTAMENTE
echo ============================================
echo.
echo Ramas creadas:
echo - main
echo - develop
echo.
pause
endlocal