@echo off
rem SPDX-License-Identifier: MIT
rem Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
rem Run Python for the topconf-figure PPT tools: the venv made by install.ps1 if present, else python.
setlocal
if defined TOPCONF_FIGURE_HOME (set "H=%TOPCONF_FIGURE_HOME%") else (set "H=%USERPROFILE%\.local\share\topconf-figure")
if exist "%H%\venv\Scripts\python.exe" (
  "%H%\venv\Scripts\python.exe" %*
) else (
  python %*
)
exit /b %errorlevel%
