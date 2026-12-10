@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ============================================
echo   Сборка Shklad
echo ============================================
echo.

taskkill /IM Shklad.exe /F >nul 2>&1
taskkill /IM ШКЛАД.exe /F >nul 2>&1

REM ============ 1. РЕЖИМ СБОРКИ ============
echo [1] Сборка одним файлом (--onefile, рекомендуется)
echo [2] Сборка папкой (--onedir, для tkinterdnd2)
set /p MODE="Выбор (1/2, Enter=1): "
if "%MODE%"=="" set MODE=1

REM ============ 2. ВЕРСИЯ ============
echo.
echo ============================================
echo   Версия
echo ============================================
echo   [1] Патч   (+0.0.1)   1.0.0 -^> 1.0.1
echo   [2] Не менять
echo   [3] Минор  (+0.1.0)   1.0.1 -^> 1.1.0
echo   [4] Мажор  (+1.0.0)   1.1.0 -^> 2.0.0
echo   [5] Вручную (ввести 1.2.3)
echo.
set /p BUMP="Выбор (Enter=1): "
if "%BUMP%"=="" set BUMP=1

REM ============ 3. ЗАВИСИМОСТИ ============
echo.
echo Проверка зависимостей...
pip install --quiet pyinstaller openpyxl pillow reportlab
if errorlevel 1 goto err

if "%MODE%"=="2" (
    pip install --quiet tkinterdnd2
)

REM ============ 4. ШРИФТЫ ============
echo.
echo Проверка шрифтов для PDF...
if not exist "DejaVuSans.ttf" (
    echo    [WARN] DejaVuSans.ttf не найден — PDF с кириллицей может не работать.
    echo    Скачай: https://dejavu-fonts.github.io/
) else (
    echo    [OK] DejaVuSans.ttf
)
if not exist "DejaVuSans-Bold.ttf" (
    echo    [WARN] DejaVuSans-Bold.ttf не найден — жирный шрифт будет обычным.
) else (
    echo    [OK] DejaVuSans-Bold.ttf
)

REM ============ 5. ОБНОВЛЕНИЕ ВЕРСИИ ============
echo.
if "%BUMP%"=="1" (
    echo Обновление версии: патч...
    if exist "bump_version.py" (
        python bump_version.py
        if errorlevel 1 goto err
    ) else (
        echo    [ERR] bump_version.py не найден
        goto err
    )
) else if "%BUMP%"=="2" (
    echo Версия не меняется.
) else if "%BUMP%"=="3" (
    echo Обновление версии: минор...
    if exist "bump_version.py" (
        python bump_version.py minor
        if errorlevel 1 goto err
    ) else (
        echo    [ERR] bump_version.py не найден
        goto err
    )
) else if "%BUMP%"=="4" (
    echo Обновление версии: мажор...
    if exist "bump_version.py" (
        python bump_version.py major
        if errorlevel 1 goto err
    ) else (
        echo    [ERR] bump_version.py не найден
        goto err
    )
) else if "%BUMP%"=="5" (
    set /p NEW_VER="Введите версию (например, 1.2.3): "
    if "!NEW_VER!"=="" (
        echo    [ERR] Версия не введена
        goto err
    )
    if exist "bump_version.py" (
        python bump_version.py !NEW_VER!
        if errorlevel 1 goto err
    ) else (
        echo    [ERR] bump_version.py не найден
        goto err
    )
) else (
    echo    [WARN] Неверный выбор — версия не меняется
)

REM ============ 6. СБОРКА ============
echo.
echo Сборка...
if "%MODE%"=="2" (
    python -m PyInstaller --windowed --name Shklad ^
        --icon=icon.ico ^
        --add-data "icon.ico;." ^
        --add-data "DejaVuSans.ttf;." ^
        --add-data "DejaVuSans-Bold.ttf;." ^
        --add-data "splash.png;." ^
        --hidden-import reportlab ^
        --hidden-import reportlab.pdfbase._fontdata ^
        --hidden-import reportlab.pdfbase._fontdata_widths_arial ^
        --hidden-import reportlab.graphics.barcode ^
        SCH66inv.py
) else (
    python -m PyInstaller --onefile --windowed --name Shklad ^
        --icon=icon.ico ^
        --add-data "icon.ico;." ^
        --add-data "DejaVuSans.ttf;." ^
        --add-data "DejaVuSans-Bold.ttf;." ^
        --add-data "help.html;." ^
        --hidden-import reportlab ^
        --hidden-import reportlab.pdfbase._fontdata ^
        --hidden-import reportlab.pdfbase._fontdata_widths_arial ^
        --hidden-import reportlab.graphics.barcode ^
        SCH66inv.py
)

if errorlevel 1 goto err

REM ============ 7. ГОТОВО ============
echo.
echo ============================================
echo   Готово!
echo ============================================
if "%MODE%"=="2" (
    echo Результат: dist\Shklad\Shklad.exe
    echo ГРАЦ!ДЕМО ДЕПЛОЙ ПРОШЕЛ УСПЕШНО!
) else (
    echo Результат: dist\Shklad.exe
    echo ГРАЦ!РЕЛИЗНЫЙ ДЕПЛОЙ ПРОШЕЛ УСПЕШНО!
)
echo.
echo Шрифты уже внутри .exe (DejaVuSans).
echo.
pause
exit /b 0

:err
echo.
echo ============================================
echo   ОШИБКА при сборке
echo ============================================
echo Смотри сообщения выше. Частые причины:
echo  - Не установлен Python
echo  - Нет доступа к интернету (pip)
echo  - Синтаксическая ошибка в SCH66inv.py
echo  - Отсутствует icon.ico
echo  - Неверный формат версии (нужно 1.2.3)
pause
exit /b 1