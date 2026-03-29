# OneClick Recon

A fast, intuitive data reconciliation tool for comparing product and serial number records between Excel files. Perfect for inventory audits, asset tracking, data validation, and ServiceNow (SNOW) data migrations.

---

## 📋 Overview

**OneClick Recon** is a Windows desktop application that automates the process of cross-referencing data between two Excel spreadsheets. It's specifically designed to handle large datasets and produce detailed reconciliation reports with minimal user effort.

### Key Features

- **One-Click Operation**: Simple GUI-based workflow—just select two files and let the tool do the work
- **Comprehensive Report Generation**: Automatically creates three output files:
  - ✅ **Matches** — Products found in both files
  - ❌ **No Matches** — Products missing from the main dataset
  - ⚠️ **Duplicates** — Duplicate records in the lookup file
- **Detailed Logging**: Full operation logs for audit trails and troubleshooting
- **Smart Data Handling**: Automatic deduplication, column cleaning, and data validation
- **Progress Tracking**: Real-time progress updates during processing
- **File Lock Detection**: Prevents errors from files open in other applications

---

## 🎯 Use Cases

### ServiceNow (SNOW) Data Migration
- Validate product data during SNOW transitions
- Cross-reference material numbers with serial numbers
- Identify orphaned records or migration mismatches

### Inventory Audits
- Reconcile physical inventory with system records
- Identify discrepancies in asset tracking
- Generate audit-ready reports

### Data Quality Assurance
- Validate data integrity between systems
- Detect duplicate records
- Find missing or mismatched data elements

### System Integration Testing
- Compare data before and after system migrations
- Validate ETL (Extract, Transform, Load) processes
- Verify data synchronization between databases

---

## 🚀 Installation & Setup

### Option 1: Run the Pre-Built Application (Recommended)

The project includes a pre-compiled Windows executable in the `OneClick_Recon_App` folder.

1. Navigate to the `OneClick_Recon_App` folder
2. Double-click `OneClick_recon.exe`
3. Follow the prompts to select your data files

**System Requirements:**
- Windows 7 or later (64-bit)
- No installation required—fully portable
- ~200 MB disk space for the application

### Option 2: Run from Python Source

If you prefer to run from source code:

**Prerequisites:**
- Python 3.8 or later
- pip (Python package manager)

**Installation Steps:**

```bash
# Clone or download the repository
cd OneClick_Recon

# Install required dependencies
pip install -r requirements.txt

# Run the application
python OneClick_Recon.py
```

**Required Python Packages:**
- `pandas` — Data manipulation and Excel reading
- `openpyxl` — Excel file support

---

## 📖 How to Use

### Step 1: Prepare Your Data Files

Ensure both Excel files are properly formatted:

**Main Data File (SMAX SNOW MP1):**
- Must contain columns: `Product Number`, `Serial Number`
- Can contain additional columns for reference
- Will be processed as-is

**Lookup Data File (SNOW Data Migration - PRODUCT NAMES):**
- Must contain columns: `Material Material`, `SD Item Serial Numbers Involved`
- Sheet name must start with "SNOW" (e.g., "SNOW_PRODUCTS", "SNOW MP1")
- Cannot use a sheet named "SUMMARY"
- System will automatically use the first valid sheet found

### Step 2: Launch the Application

Run `OneClick_recon.exe` (or `python OneClick_Recon.py`)

### Step 3: Select Files

1. **First Dialog**: Select the **main data file** (SMAX SNOW MP1)
   - Click "Open" and browse to your main Excel file
   - Click "Cancel" to exit

2. **Second Dialog**: Select the **lookup data file** (SNOW Data Migration - PRODUCT NAMES)
   - Click "Open" and browse to your lookup Excel file
   - Click "Cancel" to exit

### Step 4: Wait for Processing

- A progress window will appear
- Do NOT close the window during processing
- You can minimize the window if needed
- Processing time depends on file size (typically seconds to minutes for large datasets)

### Step 5: Review Results

After processing completes:
- Results folder automatically opens in Windows Explorer
- A summary popup shows counts of matches, duplicates, and unmatched records
- Review the generated Excel files in the results folder

---

## 📊 Output Files

All results are saved in a timestamped folder: `Comparison_Results_YYYY_MM_DD__HH_MM_SS`

### Generated Files:

#### 1. **Matches_in_[FILENAME].xlsx**
- **Content**: All records from the lookup file that were found in the main data file
- **Columns**: Includes:
  - `Lookup_A = Product Num` — Product number used for matching
  - `Lookup_B = Serial Num` — Serial number used for matching
  - All columns from the main data file (for matched records)
- **Sorting**: Organized by Product Number, then Serial Number
- **Use Case**: Verify successful data transfers or migrations

#### 2. **No_Matches_in_[FILENAME].xlsx**
- **Content**: All records from the lookup file that were NOT found in the main data file
- **Columns**: All columns from the lookup file
- **Use Case**: Identify missing products, outdated records, or data gaps

#### 3. **Duplicates_in_[FILENAME].xlsx**
- **Content**: Duplicate records found in the lookup file
- **Columns**: All columns from the lookup file
- **Use Case**: Identify and remediate duplicate entries before processing

#### 4. **comparison_log_[TIMESTAMP].log**
- **Content**: Detailed processing log with timestamps
- **Information Includes**:
  - File reads and data loads
  - Column validation
  - Deduplication statistics
  - Processing steps and row counts
  - Any warnings or errors encountered
- **Use Case**: Audit trail and troubleshooting

---

## ⚙️ Technical Details

### Data Processing Workflow

```
1. File Validation
   ├─ Check if files are locked (prevents errors)
   ├─ Verify required columns exist
   └─ Validate Excel format

2. Data Loading
   ├─ Load main data file into memory
   ├─ Search for valid sheets in lookup file (starting with "SNOW")
   └─ Load lookup file from first valid sheet found

3. Data Cleaning
   ├─ Replace newlines in column headers with spaces
   ├─ Trim whitespace from column names
   └─ Convert all values to strings for consistent comparison

4. Deduplication
   ├─ Identify duplicate rows in lookup file
   ├─ Export duplicates to separate file
   └─ Remove duplicates before matching

5. Reconciliation
   ├─ For each lookup record:
   │   ├─ Match Product Number (from "Material Material")
   │   ├─ Match Serial Number (from "SD Item Serial Numbers Involved")
   │   └─ Categorize as "Match" or "No Match"
   └─ Track all matching records with lookup context

6. Report Generation
   ├─ Save matched records with lookup identifiers
   ├─ Save unmatched records for review
   ├─ Create complete audit log
   └─ Display summary statistics

7. User Notification
   ├─ Show completion popup with summary
   └─ Auto-open results folder in Explorer
```

### Column Matching Logic

Matching uses **exact, case-sensitive comparison**:

```python
Match = (Main_Product_Number == Lookup_Product_Number) 
    AND (Main_Serial_Number == Lookup_Serial_Number)
```

**Important Notes:**
- All values are converted to strings for consistent matching
- Leading/trailing whitespace is preserved (must be exact matches)
- Empty values ("") must match empty values
- Case sensitivity means "ABC" ≠ "abc"

### Performance Characteristics

- **Lookup Algorithm**: O(n) complexity using pandas vectorized operations
- **Typical Processing Times**:
  - 1,000 records: < 1 second
  - 10,000 records: 1-2 seconds
  - 100,000+ records: 5-10 seconds
- **Memory Usage**: Depends on data volume; typically under 500 MB for large datasets
- **File I/O**: Excel reading is the primary bottleneck for very large files

---

## 🛠️ Troubleshooting

### Common Issues and Solutions

#### "File is open elsewhere"
**Problem**: Application exits with file lock error  
**Solution**: 
- Close the Excel files in Microsoft Excel
- Close the files in any other applications
- Ensure no other processes have the files open
- Try again

#### "No valid sheets found in lookup file"
**Problem**: Application can't find the lookup sheet  
**Causes**:
- Sheet name doesn't start with "SNOW"
- Sheet is named "SUMMARY"
- File is corrupted or empty
**Solution**:
- Check sheet names in the lookup file
- Ensure sheet name starts with "SNOW" (e.g., "SNOW_DATA", "SNOW MP1")
- Don't use "SUMMARY" as the sheet name
- Try opening the file in Excel to verify it's valid

#### "Required columns are missing"
**Problem**: Application can't find expected column names  
**Causes**:
- Column names don't match exactly (including capitalization and spacing)
- Columns were deleted or renamed
**Solution**:
- Verify main file has: `Product Number`, `Serial Number`
- Verify lookup file has: `Material Material`, `SD Item Serial Numbers Involved`
- Check for extra spaces or special characters in column names
- Review file structure in Excel

#### "Program Errors or Crashes"
**Problem**: Application crashes during processing  
**Tips for Resolution**:
- Check the log file for error details: `comparison_log_[TIMESTAMP].log`
- Look for common issues:
  - Non-ASCII characters in data (try removing them)
  - Merged cells in Excel (unmerge before processing)
  - Extremely large files (try processing in smaller batches)
- If using source code version, check Python version compatibility
- Run with smaller test datasets first

#### Progress Window Freezes
**Problem**: Progress window appears stuck  
**Note**: This is rarely a freeze—processing may just be slow  
**What to Do**:
- Wait at least 5-10 minutes before concluding it's stuck
- Check the log file to see if processing is occurring
- On actual freeze, you can close the window and check the results folder
- Some results may have been saved before the crash

---

## 📋 File Structure

```
OneClick_Recon/
│
├── OneClick_Recon.py              # Main application source code
├── OneClick_Recon_App/            # Pre-compiled Windows application
│   ├── OneClick_recon.exe         # Executable (double-click to run)
│   └── _internal/                 # Application dependencies
│
├── OneClick_recon.spec            # PyInstaller configuration (for rebuilding)
├── README.md                       # This file
├── Exmaple Data/                           # Sample/example data folder


### Generated Folders

When you run the application, it creates:

```
Comparison_Results_YYYY_MM_DD__HH_MM_SS/
├── Matches_in_[FILENAME].xlsx
├── No_Matches_in_[FILENAME].xlsx
├── Duplicates_in_[FILENAME].xlsx  (only if duplicates found)
└── comparison_log_[TIMESTAMP].log
```

---

## 🔧 Rebuilding from Source (Advanced)

If you want to recompile the executable after modifying the source code:

**Prerequisites:**
- Python 3.8+
- All required packages installed
- PyInstaller: `pip install pyinstaller`

**Steps:**

```bash
# Install PyInstaller
pip install pyinstaller

# Build the executable
pyinstaller OneClick_recon.spec

# Executable will be created in dist/ folder
```

**To modify the build process:**
- Edit `OneClick_recon.spec` for configuration changes
- Modify `OneClick_Recon.py` for feature changes
- Rebuild using the command above

---

## 📝 Logging and Audit Trail

Every execution creates a detailed log file:

**Location**: `Comparison_Results_YYYY_MM_DD__HH_MM_SS/comparison_log_[TIMESTAMP].log`

**Log Contents Include**:
```
2026-03-29 11:27:49,123 [INFO] === PROCESS STARTED ===
2026-03-29 11:27:49,234 [INFO] Reading DF1: C:\path\to\file.xlsx
2026-03-29 11:27:50,456 [INFO] DF1 loaded successfully. Rows: 5000 Columns: 15
2026-03-29 11:27:50,567 [INFO] Searching for a valid sheet in DF2...
2026-03-29 11:27:50,678 [INFO] Using sheet: SNOW_PRODUCTS
2026-03-29 11:27:51,789 [INFO] DF2 original columns: [...]
2026-03-29 11:27:52,890 [INFO] Processed 10 rows of DF2...
2026-03-29 11:28:15,123 [INFO] === PROCESS COMPLETE ===
```

**Use Cases for Logs**:
- Verify processing completed successfully
- Debug errors or unexpected results
- Maintain audit trail for compliance
- Troubleshoot data issues

---

## 💡 Tips & Best Practices

### Data Preparation
1. **Clean your data first**: Remove extra spaces, special characters, and formatting
2. **Check column names**: Ensure exact spelling and capitalization match
3. **Close files before running**: Prevents file lock errors
4. **Backup originals**: Always keep backups of your original Excel files

### Processing Large Files
1. **Test with small samples first**: Verify your data structure works
2. **Process in batches**: If files exceed 100K rows, consider splitting them
3. **Monitor log files**: Check logs for warnings or issues
4. **Allow sufficient processing time**: Don't interrupt the application

### Results Review
1. **Check the log first**: Look for any warnings or issues
2. **Verify record counts**: Manually spot-check results against input files
3. **Review no-matches carefully**: These may require manual investigation
4. **Archive results**: Keep timestamped results for historical reference

### Common Data Quality Issues to Address
- **Extra spaces**: Trim all cells before processing
- **Mixed case**: Standardize to consistent case (e.g., all uppercase)
- **Special characters**: Remove or standardize encoding
- **Merged cells**: Unmerge in Excel before processing
- **Blank columns**: Remove unused columns to simplify
- **Duplicate headers**: Ensure only one header row

---

## 🐛 Reporting Issues

If you encounter problems:

1. **Collect troubleshooting information**:
   - The error message displayed
   - The log file (`comparison_log_*.log`)
   - Sample of the problematic Excel file (with sensitive data removed)
   - Your Python version (if running from source): `python --version`

2. **Document the issue**:
   - What were you trying to do?
   - What files were you using?
   - What was the expected behavior?
   - What actually happened?

3. **Contact support** with this information for faster resolution

---

## 📦 Requirements

### System Requirements
- **OS**: Windows 7, 8, 10, 11 (64-bit)
- **RAM**: Minimum 2 GB (4 GB recommended for large files)
- **Disk Space**: 200 MB for application + space for data files and results
- **No Internet Required**: Works completely offline

### Python Requirements (if running from source)
- Python 3.8 or later
- pandas >= 1.0.0
- openpyxl >= 2.6.0 (for Excel support)

---

## 🎓 Additional Resources

### Understanding Your Results
- **Matches**: Expected outcomes—data successfully reconciled
- **No Matches**: Investigation required—identify why records don't match
- **Duplicates**: Data quality issue—consider deduplicating source data
- **Logs**: Complete operational history—useful for auditing and troubleshooting

### Next Steps After Running
1. Review the summary popup for quick statistics
2. Open the results folder and examine each Excel file
3. Check the log for any warnings or issues
4. Take corrective action on no-matches or duplicates as needed
5. Archive results for compliance and historical reference

---

## 🔄 Version History

**Version 1.0** (Current)
- Initial release
- Support for SNOW data reconciliation
- Excel-based file handling
- GUI-based file selection
- Duplicate detection
- Comprehensive logging

---

## 🎯 Roadmap

Potential future enhancements:
- [ ] CSV file format support
- [ ] Multiple matching criteria (not just Product + Serial)
- [ ] Custom column mapping for different data formats
- [ ] Batch processing for multiple file pairs
- [ ] Data quality reports and statistics
- [ ] Database connectivity for direct SQL queries
- [ ] Command-line interface for automation

---

**Last Updated**: March 29, 2026  
**Application Version**: 1.0
