@echo off
chcp 65001
title Avito Parser - Умный установщик

:menu
cls
echo ===============================================
echo           AVITO PARSER - ГЛАВНОЕ МЕНЮ
echo ===============================================
echo.
echo 1 - Запустить парсер (автоустановка зависимостей)
echo 2 - Только установить зависимости
echo 3 - Проверить установленные библиотеки
echo 4 - Обновить все библиотеки
echo 5 - Выход
echo.
set /p choice="Выберите действие [1-5]: "

if "%choice%"=="1" goto run_parser
if "%choice%"=="2" goto install_only
if "%choice%"=="3" goto check_libs
if "%choice%"=="4" goto update_libs
if "%choice%"=="5" goto exit
echo Неверный выбор! Нажмите любую клавишу...
pause >nul
goto menu

:run_parser
call :check_python
if errorlevel 1 (
    pause
    goto menu
)
call :install_dependencies
echo.
echo ===============================================
echo Запуск парсера...
echo ===============================================
echo.
python "AvitoParser2.0.py"
echo.
echo ===============================================
echo Программа завершена
echo ===============================================
pause
goto menu

:install_only
call :check_python
if errorlevel 1 (
    pause
    goto menu
)
call :install_dependencies
pause
goto menu

:check_libs
call :check_python
if errorlevel 1 (
    pause
    goto menu
)
echo.
echo ===============================================
echo Проверка установленных библиотек...
echo ===============================================
echo.
set LIBRARIES=requests beautifulsoup4 pandas openpyxl fake-useragent
for %%i in (%LIBRARIES%) do (
    python -c "import %%i" >nul 2>&1
    if errorlevel 1 (
        echo ✗ %%i - НЕ УСТАНОВЛЕН
    ) else (
        echo ✓ %%i - установлен
    )
)
echo.
pause
goto menu

:update_libs
call :check_python
if errorlevel 1 (
    pause
    goto menu
)
echo.
echo ===============================================
echo Обновление библиотек...
echo ===============================================
echo.
set LIBRARIES=requests beautifulsoup4 pandas openpyxl fake-useragent
for %%i in (%LIBRARIES%) do (
    echo Обновление %%i...
    pip install --upgrade %%i
    echo.
)
echo Все библиотеки обновлены!
pause
goto menu

:check_python
python --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo ОШИБКА: Python не установлен или не добавлен в PATH!
    echo.
    echo Решение:
    echo 1. Скачайте Python с https://www.python.org/downloads/
    echo 2. При установке отметьте галочку "Add Python to PATH"
    echo 3. Перезапустите компьютер после установки
    echo.
    exit /b 1
)
python --version
exit /b 0

:install_dependencies
echo.
echo ===============================================
echo Установка зависимостей...
echo ===============================================
echo.

REM Обновляем pip
echo Обновление pip...
python -m pip install --upgrade pip >nul 2>&1
pip install -r requirements.txt

REM Устанавливаем библиотеки
set LIBRARIES=requests beautifulsoup4 pandas openpyxl fake-useragent
set COUNT=0
set TOTAL=5

for %%i in (%LIBRARIES%) do (
    set /a COUNT+=1
    echo [!COUNT!/%TOTAL%] Проверка %%i...
    python -c "import %%i" >nul 2>&1
    if errorlevel 1 (
        echo Установка %%i...
        pip install %%i >nul 2>&1
        if errorlevel 1 (
            echo ✗ Ошибка установки %%i
        ) else (
            echo ✓ %%i успешно установлен
        )
    ) else (
        echo ✓ %%i уже установлен
    )
    echo.
)

echo ===============================================
echo Все зависимости готовы к работе!
echo ===============================================
exit /b 0

:exit
echo Выход...
timeout /t 2 >nul