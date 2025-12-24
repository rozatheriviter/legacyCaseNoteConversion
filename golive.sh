#!/bin/bash

# --- GPL Compliance Notice ---
# Legacy Case Note Conversion Tool Chain
# Copyright (C) 2025 Roza Jane Nil
# Licensed under GNU GPL v3
# -----------------------------

# Colors for Pop!_OS terminal
RED='\033[0;31m'
GREEN='\033[0;32m'
BLUE='\033[0;34m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

clear
echo -e "${BLUE}============================================================${NC}"
echo -e "${BLUE}       Legacy Case Note Conversion Tool Chain v2.0          ${NC}"
echo -e "${BLUE}============================================================${NC}"
echo -e "System: $(uname -s) | User: $(whoami) | Date: $(date +%F)"
echo ""

# --- 1. Environment Setup ---
echo -e "${YELLOW}[1/5] Checking Environment...${NC}"

if ! command -v python3 &> /dev/null; then
    echo -e "${RED}Error: Python 3 is not installed.${NC}"
    exit 1
fi

# Create/Activate venv
if [ ! -d "venv" ]; then
    echo "Creating virtual environment..."
    python3 -m venv venv
fi
source venv/bin/activate

# Install Dependencies (Quietly)
echo "Installing/Updating required libraries (pandas, python-docx, openpyxl, xlsxwriter, tqdm)..."
pip install --upgrade pip --quiet
pip install python-docx pandas openpyxl xlsxwriter tqdm --quiet

echo -e "${GREEN}Environment ready.${NC}"
echo ""

# --- 2. Interactive Configuration ---
echo -e "${YELLOW}[2/5] Configuration${NC}"

# Input ZIP
while true; do
    read -e -p "Enter input ZIP filename (default: archive.zip): " INPUT_ZIP
    INPUT_ZIP=${INPUT_ZIP:-archive.zip}
    if [ -f "$INPUT_ZIP" ]; then
        break
    else
        echo -e "${RED}File '$INPUT_ZIP' not found. Please try again.${NC}"
    fi
done

# Output Directory
read -e -p "Enter output directory name (default: output_casenotes): " OUTPUT_DIR
OUTPUT_DIR=${OUTPUT_DIR:-output_casenotes}

# Template File
while true; do
    read -e -p "Enter template filename (default: template.xlsx): " TEMPLATE_FILE
    TEMPLATE_FILE=${TEMPLATE_FILE:-template.xlsx}
    if [ -f "$TEMPLATE_FILE" ]; then
        break
    else
        echo -e "${RED}Template '$TEMPLATE_FILE' not found. Please try again.${NC}"
    fi
done

# Log File
LOG_FILE="conversion_log.txt"
echo "Logging details to: $LOG_FILE"
echo "--- Conversion Log Started: $(date) ---" > "$LOG_FILE"

echo ""
echo -e "${YELLOW}[3/5] Extracting & Filtering Files...${NC}"
python3 extract.py --zip "$INPUT_ZIP" --output "$OUTPUT_DIR" --log "$LOG_FILE"

echo ""
echo -e "${YELLOW}[4/5] Extracting Data to CSV...${NC}"
python3 convertDOCtoCSV.py --dir "$OUTPUT_DIR" --log "$LOG_FILE"

echo ""
echo -e "${YELLOW}[5/5] Converting CSV to Excel...${NC}"
python3 csv2xlsx.py --dir "$OUTPUT_DIR" --template "$TEMPLATE_FILE" --log "$LOG_FILE"

echo ""
echo -e "${BLUE}============================================================${NC}"
echo -e "${GREEN}Process Complete!${NC}"
echo -e "Output located in: ${YELLOW}$OUTPUT_DIR${NC}"
echo -e "Review ${YELLOW}$LOG_FILE${NC} for errors."
echo -e "${BLUE}============================================================${NC}"

# Optional: Deactivate venv
deactivate
exit 0
