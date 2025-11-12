#!/bin/bash
# Malaria RDT Analysis Toolkit - Quick Run Script
# Usage: ./run_analysis.sh <data_file.csv> [output_file.xlsx]

# Colors for output
GREEN='\033[0;32m'
BLUE='\033[0;34m'
RED='\033[0;31m'
NC='\033[0m' # No Color

echo -e "${BLUE}================================================${NC}"
echo -e "${BLUE}Malaria RDT Diagnostic Performance Analysis${NC}"
echo -e "${BLUE}================================================${NC}"
echo ""

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo -e "${RED}Error: Python 3 is not installed${NC}"
    echo "Please install Python 3.7 or higher"
    exit 1
fi

# Check if data file is provided
if [ -z "$1" ]; then
    echo -e "${RED}Error: No data file provided${NC}"
    echo ""
    echo "Usage: ./run_analysis.sh <data_file.csv> [output_file.xlsx]"
    echo ""
    echo "Example:"
    echo "  ./run_analysis.sh data.csv"
    echo "  ./run_analysis.sh data.csv results.xlsx"
    exit 1
fi

# Check if data file exists
if [ ! -f "$1" ]; then
    echo -e "${RED}Error: Data file '$1' not found${NC}"
    exit 1
fi

DATA_FILE="$1"
OUTPUT_FILE="${2:-Malaria_RDT_Analysis_Results.xlsx}"

echo -e "${GREEN}Input file:${NC} $DATA_FILE"
echo -e "${GREEN}Output file:${NC} $OUTPUT_FILE"
echo ""

# Check if required packages are installed
echo -e "${BLUE}Checking dependencies...${NC}"
python3 -c "import pandas, openpyxl, numpy, scipy" 2>/dev/null
if [ $? -ne 0 ]; then
    echo -e "${RED}Missing required packages. Installing...${NC}"
    pip install -q pandas openpyxl numpy scipy xlsxwriter
    if [ $? -ne 0 ]; then
        echo -e "${RED}Error: Failed to install required packages${NC}"
        exit 1
    fi
    echo -e "${GREEN}Dependencies installed successfully${NC}"
else
    echo -e "${GREEN}All dependencies are installed${NC}"
fi
echo ""

# Run the analysis
echo -e "${BLUE}Running analysis...${NC}"
echo ""
python3 malaria_rdt_analysis_toolkit.py "$DATA_FILE" "$OUTPUT_FILE"

if [ $? -eq 0 ]; then
    echo ""
    echo -e "${GREEN}================================================${NC}"
    echo -e "${GREEN}Analysis completed successfully!${NC}"
    echo -e "${GREEN}Results saved to: $OUTPUT_FILE${NC}"
    echo -e "${GREEN}================================================${NC}"
else
    echo ""
    echo -e "${RED}================================================${NC}"
    echo -e "${RED}Analysis failed. Please check the error messages above.${NC}"
    echo -e "${RED}================================================${NC}"
    exit 1
fi
