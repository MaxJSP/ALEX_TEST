@echo off
title Build – Risk Aggregation Tool
echo.
echo  ============================================================
echo   Building RiskAggregationTool.exe
echo   This may take 1-2 minutes on first run.
echo  ============================================================
echo.

:: Install PyInstaller if needed
pip install pyinstaller --quiet --upgrade

:: Build the exe – single file, no console window
pyinstaller ^
  --onefile ^
  --windowed ^
  --collect-data customtkinter ^
  --name "RiskAggregationTool" ^
  aggregate_risk_12m.py

echo.
if exist "dist\RiskAggregationTool.exe" (
    :: Copy the exe directly to the Desktop
    copy /Y "dist\RiskAggregationTool.exe" "%USERPROFILE%\Desktop\RiskAggregationTool.exe" >nul

    echo  ============================================================
    echo   SUCCESS!
    echo   RiskAggregationTool.exe is now on your Desktop.
    echo   You can double-click it directly – no Python needed.
    echo  ============================================================
) else (
    echo  Build failed – check the messages above for errors.
)
echo.
pause
