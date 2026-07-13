# Daily Release Automation

## Overview

This project automates the daily release process for the MilQuote software application by performing a series of tasks that would otherwise require manual intervention. It is designed to run as a scheduled job and ensures that each daily build is consistent, backed up, and ready for worldwide distribution.

## Features

- Updates application metadata and version information
- Creates backups of the SQL database before each release
- Builds the application executable (`.exe`)
- Packages the release into an ISO image (`.iso`)
- Automates repetitive release tasks to reduce manual effort and human error

## Technology Stack

- **Python 3**
- Standard Library
- `pyautogui` – Desktop automation for build and packaging workflows
- `requests` – API and network communication
- `openpyxl` – Reading and updating Excel files
- SQL database utilities
- Windows batch/build tools

## Workflow

The script performs the following steps:

1. Updates release metadata and version information.
2. Creates a backup of the production SQL database.
3. Validates required files and directories.
4. Builds the Windows executable (`.exe`).
5. Packages the release into an ISO (`.iso`).
6. Stores build artifacts in the designated output location for global distribution.
7. Uploads to OneDrive for daily testing.

## Requirements

- Python 3.x
- Required Python packages:
  - pyautogui
  - requests
  - openpyxl
- Access to the SQL database
- Windows build environment
- Appropriate permissions for backup, build, and packaging operations

Install dependencies with:

```bash
pip install pyautogui requests openpyxl openpyxl
```

## Configuration

Before running the script, configure:

- Database connection settings
- Output directories
- Build paths
- ISO creation tool paths (if applicable)
- Metadata/version information

## Running

Execute the script manually:

```bash
python daily_release.py
```

Or configure it to run automatically using Windows Task Scheduler or another scheduling system.

## Output

A successful execution will produce:

- SQL database backup
- Updated application metadata
- Compiled Windows executable (`.exe`)
- Release ISO (`.iso`)
- Execution logs (if enabled)

## Error Handling

The script includes validation and error handling for:

- Database backup failures
- Missing files or directories
- Build failures
- Packaging errors
- Network or file system issues

## Purpose

This automation streamlines the daily software release process by ensuring every build is:

- Backed up before deployment
- Consistently packaged
- Ready for distribution
- Repeatable and reliable with minimal manual intervention

## Notes

This project is intended for use within the organization's release pipeline and assumes access to the required infrastructure and build environment.