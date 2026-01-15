@echo off
chcp 65001 >nul
echo ===================================
echo הגדרת משימה שבועית לדוח איחורי טיוטה
echo ===================================
echo.

REM Get the directory where this script is located
set SCRIPT_DIR=%~dp0
set PYTHON_SCRIPT=%SCRIPT_DIR%weekly_audit_report.py

echo יוצר משימה מתוזמנת ליום ראשון בשעה 08:00...
echo.

REM Delete existing task if exists
schtasks /delete /tn "WeeklyAuditReport" /f >nul 2>&1

REM Create new scheduled task
REM SUNDAY = 1 in Windows Task Scheduler
schtasks /create /tn "WeeklyAuditReport" /tr "python \"%PYTHON_SCRIPT%\"" /sc weekly /d SUN /st 08:00 /ru "%USERNAME%" /rl HIGHEST /f

if %errorlevel% equ 0 (
    echo.
    echo ===================================
    echo המשימה נוצרה בהצלחה!
    echo.
    echo שם המשימה: WeeklyAuditReport
    echo זמן הרצה: כל יום ראשון בשעה 08:00
    echo הדוחות יישמרו בתיקיית: %SCRIPT_DIR%reports\
    echo ===================================
) else (
    echo.
    echo שגיאה ביצירת המשימה. נסה להריץ כמנהל מערכת.
)

echo.
pause
