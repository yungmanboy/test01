@echo off
rem v2 integrated processing: every SECTION_DATA file in Downloads -> one result file (opens in Excel).
rem Close the watcher window (SECTION_DATA_Auto.bat) first. Drop files on this file: just those files.
"%~dp0runtime\python.exe" "%~dp0app\integrate.py" --open %*
pause
