@echo off
chcp 65001 >nul
setlocal

set "REPORT_DIR=C:\Users\chuanhsu\Desktop\0703wworkapace\workspace\C#\Attendance\Attendance\bin\Debug\export"
set "SENT_DIR=C:\Users\chuanhsu\Desktop\0703wworkapace\workspace\C#\Attendance\Attendance\bin\Debug\export\Sent"

set "SMTP_SERVER=ms.mailcloud.com.tw"
set "SMTP_PORT=25"
set "SENDER_EMAIL=chuanhsu@neotec.com.tw"
set "SENDER_USER=chuanhsu@neotec.com.tw"

:: 測試輪次：各部門先統一寄給 neo_mis@neotec.com.tw
set "TO_RD1=AlexChiu@neotec.com.tw"
::set "TO_RD2=neo_mis@neotec.com.tw"
::set "TO_ENG=neo_mis@neotec.com.tw"
::set "TO_MARKETING=neo_mis@neotec.com.tw"
::set "TO_QA=neo_mis@neotec.com.tw"
set "TO_SALES=Johnson@neotec.com.tw"
set "GRP_MANAGER=williamho@wyer.com.tw,williamho@neotec.com.tw,lcho@neotec.com.tw,irischiang@neotec.com.tw,yeatsyang@neotec.com.tw,neo_mis@neotec.com.tw"
set "TO_ALL=%GRP_MANAGER%"

if not exist "%REPORT_DIR%" (
    echo [錯誤] 找不到報表資料夾: "%REPORT_DIR%"
    pause
    exit /b 1
)

if not exist "%SENT_DIR%" (
    mkdir "%SENT_DIR%"
)

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Send-Attendance.ps1"

echo.
echo 處理完成。
pause