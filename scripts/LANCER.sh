#!/bin/bash
# RFTicketTracker - LANCER.sh
# Run this script to generate the weekly ticket tracking report.

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

echo "========================================"
echo "  RFTicketTracker - Weekly Report"
echo "========================================"
echo ""

if [ ! -f "rf_ticket_tracker" ]; then
    echo "ERROR: rf_ticket_tracker not found in this directory."
    echo "Make sure you extracted all files from the archive."
    exit 1
fi

echo "Running ticket analysis..."
echo ""

./rf_ticket_tracker --input-dir input
if [ $? -ne 0 ]; then
    echo ""
    echo "ERROR: The tool encountered a problem. See above for details."
    exit $?
fi

echo ""
echo "Report generated in: output/Update_Status_output.xlsx"
echo ""
echo "========================================"
echo "  Done!"
echo "========================================"
