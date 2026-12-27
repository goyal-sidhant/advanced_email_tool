@echo off
rem T7: opens ONE made-up email in the real Outlook, for you to look at. It never sends one.
rem Only the author starts this file, by a double-click, in the second working copy:
rem C:\Apps-dev\advanced_email_tool\tests\manual
rem In the usual project folder it does not start, and says why.
rem What to look at in the window Outlook opens is printed in the black window. Please do not click Send there.

rem The switch ends with this file
setlocal
set "AET_REAL_OUTLOOK_SMOKE=1"

rem From the top of the project
cd /d "%~dp0..\.."
py -3.14 -B -m pytest tests/test_office_pc_smoke.py -s

rem So that the black window stays until you have read it
pause
