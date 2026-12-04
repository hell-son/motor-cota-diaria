@echo off
chcp 65001 > nul
echo ====================================================================
echo  MOTOR COTA DIARIA — COMPILADOR EXECUTÁVEL DESKTOP (V2.0)
echo ====================================================================
echo [1/2] Compilando interface React (Vite)...
call npm run build
if %errorlevel% neq 0 (
    echo [ERRO] Falha ao compilar o React.
    pause
    exit /b %errorlevel%
)
echo [OK] Interface compilada com sucesso em dist/!

echo [2/2] Empacotando executavel Windows com PyInstaller...
backend\.venv\Scripts\pyinstaller --noconfirm --onedir --distpath dist_desktop --name "MotorCotaDiaria" --add-data "dist;dist" backend\main_desktop.py
if %errorlevel% neq 0 (
    echo [ERRO] Falha no empacotamento do executavel.
    pause
    exit /b %errorlevel%
)

echo ====================================================================
echo [SUCESSO] Aplicativo desktop gerado com sucesso!
echo Pasta do executavel: dist_desktop\MotorCotaDiaria\
echo Arquivo principal:   dist_desktop\MotorCotaDiaria\MotorCotaDiaria.exe
echo ====================================================================
pause
