# Electron Desktop Edition — Not Done Weekly Report Analyzer

Running the Electron desktop version eliminates network file uploads completely — your large `.xlsb` and `.xlsx` workbooks are read and processed directly from your local disk in seconds.

## Quick Start on Windows

1. Extract this folder anywhere on your PC.
   **No manual Node.js setup required:** if Node.js is not installed on your PC (or not in `PATH`), the launcher automatically downloads a portable copy of Node.js 22 LTS into `.node\` without needing administrator rights.
2. **Option A — Run directly:** Double-click `Run-Desktop.bat`.
   It installs Electron once, builds the bundled backend, and opens the desktop window.
3. **Option B — Build standalone Windows packages:** Double-click `Build-Desktop-EXE.bat`.
   It creates both a non-admin Installer (`.exe`) and a Fast ZIP (`.zip` — extract once and open in ~1s) inside the `release\` folder.
