@echo off
REM Malaria RDT Analysis Toolkit - Quick Run Script for Windows
REM Usage: run_analysis.bat <data_file.csv> [output_file.xlsx]

echo ================================================
echo Malaria RDT Diagnostic Performance Analysis
echo ================================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed
    echo Please install Python 3.7 or higher from python.org
    pause
    exit /b 1
)

REM Check if data file is provided
if "%1"=="" (
    echo Error: No data file provided
    echo.
    echo Usage: run_analysis.bat ^<data_file.csv^> [output_file.xlsx]
    echo.
    echo Example:
    echo   run_analysis.bat data.csv
    echo   run_analysis.bat data.csv results.xlsx
    pause
    exit /b 1
)

REM Check if data file exists
if not exist "%1" (
    echo Error: Data file '%1' not found
    pause
    exit /b 1
)

set DATA_FILE=%1
if "%2"=="" (
    set OUTPUT_FILE=Malaria_RDT_Analysis_Results.xlsx
) else (
    set OUTPUT_FILE=%2
)

echo Input file: %DATA_FILE%
echo Output file: %OUTPUT_FILE%
echo.

REM Check if required packages are installed
echo Checking dependencies...
python -c "import pandas, openpyxl, numpy, scipy" 2>nul
if errorlevel 1 (
    echo Missing required packages. Installing...
    pip install -q pandas openpyxl numpy scipy xlsxwriter
    if errorlevel 1 (
        echo Error: Failed to install required packages
        pause
        exit /b 1
    )
    echo Dependencies installed successfully
) else (
    echo All dependencies are installed
)
echo.

REM Run the analysis
echo Running analysis...
echo.
python malaria_rdt_analysis_toolkit.py "%DATA_FILE%" "%OUTPUT_FILE%"

if errorlevel 1 (
    echo.
    echo ================================================
    echo Analysis failed. Please check the error messages above.
    echo ================================================
    pause
    exit /b 1
) else (
    echo.
    echo ================================================
    echo Analysis completed successfully!
    echo Results saved to: %OUTPUT_FILE%
    echo ================================================
    pause
)
