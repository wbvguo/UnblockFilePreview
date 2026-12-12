# UnblockFilePreview <a href="https://github.com/wbvguo/UnblockFilePreview/"><img src="img/UnblockFilePreview.png" align="right" height="160" alt="UnblockFilePreview" /></a>


When previewing files downloaded from the internet, you may see this warning:

> **"The file you are attempting to preview could harm your computer. If you trust the file and the source you received it from, open it to view its contents."**

This happens because Windows marks downloaded files with a "Mark of the Web" (MOTW) flag, which blocks preview functionality for security reasons. **UnblockFilePreview** removes this flag from trusted files, enabling preview in File Explorer for PDFs, images, text documents, scripts, and other blocked files.


## Before and After UnblockFilePreview

**Before:** Files downloaded from the internet cannot be previewed in File Explorer and show a security warning.

![Before: Files blocked from preview](img/before-UnblockFilePreview.png)

**After:** Files can be previewed normally in File Explorer as trusted files.

![After: File previews enabled with UnblockFilePreview](img/after-UnblockFilePreview.png)


## Installation

This software currently only supports Windows OS.

### Option 1: Download Release Executable
**Download and Run:**
1. Download the latest release executable from the [Releases](https://github.com/wbvguo/UnblockFilePreview/releases) page
2. Extract the files to a folder of your choice
3. Run `UnblockFilePreview.exe` (no installation required)

### Option 2: Build from Source

**Requirements:**
- .NET 8.0 SDK (download from [Microsoft](https://dotnet.microsoft.com/download/dotnet/8.0) if not already installed)


**Building:**

1. Clone or download this repository

2. Open a Windows PowerShell terminal in the project directory

3. Clean, restore dependencies, and build:
   ```powershell
   Remove-Item -Recurse -Force bin, obj -ErrorAction SilentlyContinue
   dotnet restore
   dotnet build
   ```

4. Run the application:
   ```powershell
   dotnet run
   ```
   
   Or build a release executable:

   **1) Framework-dependent** (requires .NET 8 on the target machine):
   ```powershell
   dotnet publish -c Release
   ```
   Output: `bin/Release/net8.0-windows/publish/UnblockFilePreview.exe`
   

   **2) Self-contained single-file** (*recommended*; portable, no .NET install required):
   ```powershell
   dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
   ```
   Output: `bin/Release/net8.0-windows/win-x64/publish/UnblockFilePreview.exe`

## Usage

### Interface Overview

![UnblockFilePreview Interface](img/UnblockFilePreview_interface.png)

### Step-by-Step Guide

1. **Select a folder**: Click "Select Folder" to choose the directory containing files you want to unblock.

2. **Configure options**:
   - **Recurse subfolders**: Check this to scan files in subdirectories as well
   - **Include Office docs**: Check this to include Microsoft Office files (.doc/.docx, .xls/.xlsx, .ppt/.pptx, etc.) in the scan
   - **Include Code scripts**: Check this to include Python, R, MATLAB, C++, Rust, shell, R Markdown, Quarto, PowerShell, JavaScript/TypeScript, and other common script formats
   - **File types**: Select which file extensions to scan for (default includes PDFs, images, and text files)

3. **Scan for blocked files**: Click "Scan" to find files that are blocked from preview. The results will appear in the file list.

4. **Review files**: Browse the list of blocked files. You can see the file path and status.

5. **Dry run (optional)**: Check "Dry Run" to see what would be changed without actually modifying any files. This is recommended for first-time use.

6. **Unblock files**: 
   - Select one or more files from the list
   - Click "Unblock Selected" to remove the "Mark of the Web" flag from the selected files
   - The log area will show the results of the operation
   
   > **Safety note:** Only unblock files from sources you trust! This utility removes Windows security warnings, so use it responsibly.

> Note: after unblock, you may need to reopen Windows Explorer window to see the effects

## Project Details

- **Framework**: .NET 8.0 Windows
- **UI**: Windows Forms
- **Target**: Windows executable (WinExe)
- **Dependencies**: Ookii.Dialogs.WinForms (v4.0.0) - Provides Windows-style folder selection dialogs
