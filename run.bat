title Doc Toolkit Launcher
echo ===================================================
echo          Starting Doc Toolkit...
echo ===================================================

echo Checking for updates to dependencies...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo.
    echo [WARNING] Failed to install some requirements.
    echo You may need to install Microsoft C++ Build Tools or Check your Python installation.
    echo Press any key to try running the app anyway...
    pause >nul
)

echo.
echo Launching Application...
streamlit run app.py

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Application crashed or failed to start.
    pause
)
