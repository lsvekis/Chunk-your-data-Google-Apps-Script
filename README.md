# Google Apps Script — Chunking Data to Avoid Timeouts

This repository provides a complete working example for processing large Google Sheets datasets without hitting:

**Exception: Exceeded maximum execution time**

## Features
✔ Chunked row processing  
✔ Automatic resume via time-based triggers  
✔ Test data generator (5,000 sample rows)  
✔ One-click `runFullTest()` execution  

## Files
- **Code.gs** — main chunking logic  
- **Setup.gs** — creates sample data  
- **Test.gs** — one-click test routine  
- **README.md** — documentation  

## Usage
1. Create a standalone Apps Script project.  
2. Add all `.gs` files.  
3. Set your spreadsheet ID in `Code.gs`.  
4. Run `runFullTest()`.

You're ready to process massive datasets safely!
