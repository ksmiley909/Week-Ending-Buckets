# Expand Week Ending to Daily (Excel/VBA)

A simple Excel VBA macro that converts **"Week Ending [date]" Style** entries into **Daily Rows** with their corresponding **Week Ending Buckets**, making it easier to analyze, chart, and most importantly join/juxtapose consumption data with disparately formatted datasets. 

-------------------------------------------------------

## Features

* Scans your worksheet for **"Week Ending"** text
* Expands **"Week Ending"** buckets into columns of **7 consecutive daily dates**
* Lightweight, straightforward and easy to run in any Excel workbook

-------------------------------------------------------

## Example:

### Input

```(text)
Week Ending 02/14/2026
```

### Output 

```(text -> Two Columns)
02/08/2026   Week Ending 02/14/2026
02/09/2026   Week Ending 02/14/2026
02/10/2026   Week Ending 02/14/2026
02/11/2026   Week Ending 02/14/2026
02/12/2026   Week Ending 02/14/2026
02/13/2026   Week Ending 02/14/2026
02/14/2026   Week Ending 02/14/2026
```

-------------------------------------------------------

## To Use

### Option 1: Import `.bas` file (Recommended)

1. Open the Excel file included in the directory
2. Press `ALT + F11` to open the VBA editor
3. Go to **File → Import File…**
4. Select Module 1 -> `ExpandWeekEndingToDaily.bas`

### Option 2: Copy & Paste

1. Open VBA editor (ALT + F11)
2. Insert → Module
3. Paste the macro code
4. ALT ALT + F8 + 'Run'

-------------------------------------------------------

## Notes

* Columns **C and D will be cleared** before output is written
* The macro scans the **entire used range** of the active sheet
* Clean, consistent input data works best




"# Week-Ending-Buckets" 
