@echo off
chcp 65001 > nul
title Hotel Matcher - Ozon Travel & Ostrovok
cls
echo =====================================================================
echo  Hotel Matcher Ozon Desktop UI • Запуск приложения
echo =====================================================================
echo.

if exist "HotelMatcherOzon.exe" (
    echo Запуск HotelMatcherOzon.exe...
    start "" "HotelMatcherOzon.exe"
    exit /b 0
)

if exist "app_hotel_matcher_ozon.py" (
    echo Запуск через Python...
    python app_hotel_matcher_ozon.py
    if errorlevel 1 (
        echo.
        echo [Ошибка запуска] Нажмите любую клавишу для выхода...
        pause > nul
    )
    exit /b 0
)

echo [Ошибка] Файлы приложения не найдены!
pause
