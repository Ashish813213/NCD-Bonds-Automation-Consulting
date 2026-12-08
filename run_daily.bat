@echo off
rem Called by Windows Task Scheduler (task name: NCD Bond Tracker).
rem Uses the same logging as a manual run - see run_tracker.bat.
set NCD_NOPAUSE=1
call "%~dp0run_tracker.bat"
