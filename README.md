# Coded-Daily-inventory
Automated inventory management system using Google Apps Script for industrial production units.

## Features
- **Daily Rollover:** Automated duplication of stock sheets with date updates and carry-over of final quantities.
- **Data Extraction:** Smart extraction of specific columns for management reporting using markers.
- **Business Continuity:** Designed as a failover system to ensure real-time visibility during ERP downtime.

## How to use
1. Open your Google Sheet.
2. Go to `Extensions` > `Apps Script`.
3. Copy the code from `inventory_automation.gs` and paste it there.
4. Set up your triggers or buttons in the sheet (import macros).