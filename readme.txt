=====================================
FEEDBACK REPORT GENERATOR V2.0
=====================================

REQUIREMENTS:
-------------
â€¢ Python 3.8 or higher (setup.bat will find it automatically)
â€¢ Internet connection (for first-time setup only)
â€¢ Template file: "SJEC Word File.docx" (must be in the same folder)

NOTE: You don't need to manually install Python libraries - setup.bat handles everything!


QUICK START (AUTOMATED SETUP):
-------------------------------
1. Double-click "setup.bat"
   
2. The setup will automatically:
   âœ“ Find Python on your system (even if not in PATH)
   âœ“ Install pip if missing
   âœ“ Install all required libraries (python-docx, pandas, openpyxl, pyinstaller)
   âœ“ Build Feedback.exe
   âœ“ Copy files to C:\Feedback Report Generator
   âœ“ Create a desktop shortcut for easy access

3. Done! A desktop shortcut "Feedback Report Generator" will be created
   
4. Double-click the desktop shortcut to run the application


INSTALLATION LOCATIONS:
-----------------------
â€¢ Application Files: C:\Feedback Report Generator
  (or %USERPROFILE%\Feedback Report Generator if no admin rights)
â€¢ Desktop Shortcut: Feedback Report Generator.lnk


HOW TO USE THE APPLICATION:
---------------------------
1. Launch the application:
   â€¢ Double-click the desktop shortcut "Feedback Report Generator"
   â€¢ OR navigate to C:\Feedback Report Generator and run Feedback.exe
   â€¢ OR run directly from source: python feedback.py

2. Select Excel file(s):
   â€¢ Click "Browse Files" button
   â€¢ Select one or multiple Excel (.xlsx) files
   â€¢ Files must be exported from Google Forms

3. Generate reports:
   â€¢ Click "Generate Report" button
   â€¢ Progress bar will show the status
   â€¢ The application will create Word documents with:
     âœ“ SJEC institutional header and logo on all pages
     âœ“ Faculty/Course feedback reports with ratings and suggestions
     âœ“ Facility feedback reports with ratings
     âœ“ Professional formatting with blue headings
     âœ“ Signature blocks for HOD and Faculty

4. Output location:
   â€¢ Generated .docx files are saved in the same folder as your Excel files
   â€¢ Each Excel file creates one corresponding Word document
   â€¢ Files with errors will be skipped automatically


EXCEL FILE FORMAT:
------------------
For Faculty Feedback:
  â€¢ Must contain columns: Faculty, Course, Year (optional)
  â€¢ Feedback questions in format: "Feedback [Question text]"
  â€¢ Active Learning questions in format: "Active Learning Feedback [Question text]"

For Facility Feedback:
  â€¢ Questions numbered as: "1. Question text", "2. Question text", etc.
  â€¢ Facility name in column


TROUBLESHOOTING:
----------------
Setup Issues:
â€¢ "Python not found" - Install Python 3.8+ from python.org (check "Add to PATH")
â€¢ "No internet connection" - Connect to internet for first-time setup
â€¢ Setup fails - Run setup.bat as Administrator

Application Issues:
â€¢ "Template file not found" - Ensure "SJEC Word File.docx" is in C:\Feedback Report Generator
â€¢ "Permission denied" - Close any open Excel/Word files before generating reports
â€¢ "Format error" - Check Excel file matches Google Forms export format
â€¢ Files with errors are automatically skipped with error messages

Desktop Shortcut Issues:
â€¢ Shortcut not created - Manually copy Feedback.exe to desktop, right-click > Create Shortcut
â€¢ Shortcut doesn't work - Verify files exist in C:\Feedback Report Generator


FILES IN THIS PACKAGE:
----------------------
â€¢ feedback.py          - Main Python script
â€¢ setup.bat            - Automated setup and build script
â€¢ setup.txt            - Backup copy of setup.bat
â€¢ SJEC Word File.docx  - Template with institutional header/logo (REQUIRED)
â€¢ icon.ico             - Application icon
â€¢ readme.md.txt           - This documentation

Auto-Generated Folders (Safe to Delete):
â€¢ dist/                - Contains built executable
â€¢ build/               - Temporary build files
â€¢ Feedback.spec        - PyInstaller specification file


MANUAL INSTALLATION (Alternative):
-----------------------------------
If setup.bat doesn't work, install manually:

1. Install Python 3.8+ from python.org (check "Add to PATH")

2. Open Command Prompt and run:
   pip install python-docx pandas openpyxl pyinstaller

3. Navigate to the project folder and run:
   pyinstaller --onefile --windowed --icon=icon.ico feedback.py

4. Copy dist\Feedback.exe and "SJEC Word File.docx" to desired location


IMPORTANT NOTES:
----------------
â€¢ "SJEC Word File.docx" MUST be in the same folder as Feedback.exe
â€¢ Template file contains the institutional header and logo
â€¢ The application will not work without the template file
â€¢ For clean reinstall, delete dist, build folders and run setup.bat again
â€¢ Desktop shortcut is automatically created during setup


SYSTEM REQUIREMENTS:
--------------------
â€¢ Windows 7 or later
â€¢ Python 3.8 or higher
â€¢ 100 MB free disk space
â€¢ Internet connection (for initial setup only)


VERSION HISTORY:
----------------
V2.0 - Current Version
â€¢ Automated setup with desktop shortcut creation
â€¢ Enhanced Python detection (works without PATH)
â€¢ Robust error handling and file validation
â€¢ Automatic library installation
â€¢ Blue color formatting for headings
â€¢ Template header on all report pages
â€¢ Improved user interface with progress tracking


For questions or support, contact your system administrator.

