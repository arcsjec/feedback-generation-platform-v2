# Troubleshooting Guide - Feedback Report Generator

## Build Warnings Explained

### Non-Critical Warnings (Safe to Ignore)

The following warnings appear during the PyInstaller build process but **do not affect** the application's functionality:

#### 1. Missing Optional Libraries
```
WARNING: Hidden import "scipy.special._cdflib" not found!
WARNING: Hidden import "pysqlite2" not found!
WARNING: Hidden import "MySQLdb" not found!
WARNING: Hidden import "psycopg2" not found!
WARNING: Library not found: could not resolve 'tbb12.dll'
```

**Explanation:** These are optional dependencies for advanced features in pandas, scipy, and numba that the Feedback Generator does not use. PyInstaller warns about them but they are not required for:
- Reading Excel files (.xlsx)
- Editing Word documents (.docx)
- Creating the GUI interface

**Action:** No action needed. The application will work perfectly without these libraries.

#### 2. Connection Warnings
```
WARNING: Retrying after connection broken by 'NewConnectionError'
```

**Explanation:** This appears when pip tries to upgrade itself but encounters temporary network issues. The upgrade still completes successfully.

**Action:** No action needed. The setup continues normally.

---

## Fixed Issues

### ✅ Desktop Shortcut Creation (FIXED)

**Previous Issue:** Desktop shortcut failed to save with error:
```
WshShortcut.Save: Unable to save shortcut "C:\Feedback Report Generator.lnk"
```

**Root Cause:** The script was using relative paths instead of absolute paths, and the VBS script couldn't resolve the proper desktop location.

**Fix Applied:**
- Now uses absolute paths for all file references
- Properly detects Desktop location (including OneDrive Desktop)
- Uses expanded environment variables
- Creates the shortcut with full path resolution

### ✅ File Bundling (FIXED)

**Previous Issue:** `SJEC Word File.docx` and `icon.ico` were bundled inside the EXE but the application couldn't find them at runtime.

**Root Cause:** The `get_application_path()` function was looking in the wrong directory. PyInstaller extracts bundled files to a temporary `_MEIPASS` folder, not the EXE's directory.

**Fix Applied:**
```python
def get_application_path():
    if getattr(sys, 'frozen', False):
        # Use PyInstaller's temporary extraction folder
        return sys._MEIPASS
    else:
        # Use script directory when running as .py
        return os.path.dirname(os.path.abspath(__file__))
```

---

## How the Application Works

### File Bundling
The PyInstaller command bundles files into the EXE:
```batch
--add-data "SJEC Word File.docx;." --add-data "icon.ico;."
```

At runtime:
1. PyInstaller extracts bundled files to a temporary folder (`_MEIPASS`)
2. The application accesses files via `sys._MEIPASS`
3. Files are automatically cleaned up when the application closes

### Running the Setup

1. **Run setup.bat** - This will:
   - Install Python dependencies
   - Build the EXE with PyInstaller
   - Create a desktop shortcut

2. **Launch the Application:**
   - Double-click the desktop shortcut, OR
   - Run `dist\Feedback.exe` directly

3. **Use the Application:**
   - Select one or more Excel files (.xlsx)
   - Click "Generate Report"
   - Feedback reports will be created in the same folder as the Excel files

---

## Verifying the Build

After running `setup.bat`, verify:

✅ **EXE Created:** `dist\Feedback.exe` exists  
✅ **Desktop Shortcut:** Check your Desktop for "Feedback Report Generator.lnk"  
✅ **Files Bundled:** The EXE contains everything needed (no external files required)

### Test the Application

1. Launch the EXE
2. The GUI should open with the SJEC logo (if icon loads correctly)
3. Select a test Excel file
4. Generate a report
5. Check that the output Word document uses the SJEC template

---

## Common Issues

### Issue: "Template file not found"
**Cause:** The bundled `SJEC Word File.docx` is not being found  
**Solution:** Ensure `sys._MEIPASS` is used (already fixed in latest version)

### Issue: Icon doesn't appear
**Cause:** Icon file missing or path incorrect  
**Solution:** Verify `icon.ico` exists in the project folder before building

### Issue: Desktop shortcut doesn't work
**Cause:** Shortcut path is incorrect  
**Solution:** Manually create shortcut to `dist\Feedback.exe` or re-run `setup.bat`

---

## Dependencies

### Required Python Packages
- `python-docx` - Word document manipulation
- `pandas` - Excel file reading
- `openpyxl` - Excel file format support
- `pyinstaller` - EXE creation

### Optional (Installed by pandas but not used)
- `scipy` - Scientific computing
- `numpy` - Numerical arrays
- `matplotlib` - Plotting (only needed if generating charts)
- `numba` - Performance optimization

---

## System Requirements

- **OS:** Windows 7 or later (Windows 10/11 recommended)
- **Python:** 3.8 or higher (3.13.9 tested)
- **Disk Space:** ~200 MB for EXE and dependencies
- **Memory:** 512 MB minimum

---

## Support

If you encounter any issues:

1. Check the warnings above to see if they're non-critical
2. Verify all required files exist:
   - `Feedback.py`
   - `SJEC Word File.docx`
   - `icon.ico`
   - `setup.bat`
3. Re-run `setup.bat` to rebuild the application
4. Check the `build\Feedback\warn-Feedback.txt` file for detailed warnings

---

## Changelog

**Version 2.0 - Latest**
- ✅ Fixed desktop shortcut creation with absolute paths
- ✅ Fixed file bundling to use `sys._MEIPASS`
- ✅ Added comprehensive error messages
- ✅ Improved multi-file processing
- ✅ Added progress bar for batch operations
