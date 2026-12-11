@echo off
rem Double-click: watch the Downloads folder (close the window to stop).
rem Drop SECTION_DATA files on this file: process just those files.
"%~dp0runtime\python.exe" "%~dp0app\app.py" %*
