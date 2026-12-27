@echo off
rem The practice window: the real window of the Advanced Email Tool with a pretend Outlook. Nothing is sent.
rem Start it by a double-click in the second working copy: C:\Apps-dev\advanced_email_tool\tests\manual
rem No black window stays open. If the practice window cannot start, a small box says why.
start "" /D "%~dp0..\.." pyw -3.14 -B "%~dp0practice_window.py"
