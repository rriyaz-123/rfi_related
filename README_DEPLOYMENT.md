# RFI Desktop App - Deployment Guide

## Problem Resolved
The exe was failing on target machines with "Python was not found" because it tried to spawn external Python processes. This has been fixed by executing scripts in-process.

## Quick Fix Summary
1. **Root Cause**: The app used `subprocess.Popen(["python", script, date])` which requires system Python
2. **Solution**: Refactored to use `runpy.run_path()` to execute scripts within the same process
3. **Dependencies**: Updated PyInstaller spec to include all runtime dependencies

## Building the Fixed Exe

### Prerequisites
```powershell
# Ensure you have PyInstaller
pip install pyinstaller

# Install all required dependencies
pip install -r requirements.txt
```

### Build Process
```powershell
# From the project directory (D:\Datacenter_stargate\rfi_related)
pyinstaller -y rfi_desktop_app_stargate.spec
```

The exe will be created at:
- `dist\rfi_desktop_app_stargate\rfi_desktop_app_stargate.exe`

### Testing the Build
1. **Local Test**: Run the exe on your development machine
2. **Clean Machine Test**: Test on a machine without Python installed
3. **Functionality Test**: 
   - Enter a date (e.g., 27-10-2025 or 20251027)
   - Click "Run Response to RFI"
   - Verify output streams in the GUI without "Python was not found" errors

## Deployment Package Contents

The `dist\rfi_desktop_app_stargate\` folder contains:
- `rfi_desktop_app_stargate.exe` - Main executable
- `_internal\` folder with all dependencies and bundled files:
  - Python scripts (rfi_response.py, rfi_submission.py, etc.)
  - WebDrivers (msedgedriver.exe)
  - Configuration files (config_rfi.json)
  - All Python libraries and dependencies

**Important**: Deploy the entire `rfi_desktop_app_stargate` folder, not just the .exe file.

## Configuration

The app expects `config_rfi.json` in the same directory as the executable. Users can:
1. Edit the config file directly, or
2. Use the "Edit Config" button in the GUI

Required config fields:
- `username` / `password` - API credentials
- `username_selenium` / `password_selenium` - UI login credentials  
- `project_id` - Project identifier
- `rfiresponsecorrtype` - Correspondence type ID
- `rfiresponsefolderpath` - Output folder path
- Additional optional fields for other correspondence types

## Key Changes Made

### 1. Script Execution Method
**Before**: `subprocess.Popen(["python", script, date])`
**After**: `runpy.run_path(script_path, run_name="__main__")`

### 2. PyInstaller Spec Updates
```python
hiddenimports = (
    collect_submodules('redshift_connector')
    + collect_submodules('pyarrow') 
    + collect_submodules('fitz')  # PyMuPDF
    + collect_submodules('bs4')
    + collect_submodules('pandas')
    + collect_submodules('selenium')
    # ... plus other dependencies
)
```

### 3. Dependencies Added
- beautifulsoup4>=4.12.3
- PyMuPDF>=1.24.10  
- pywin32>=306

## Troubleshooting

### Common Issues

**"ModuleNotFoundError" in exe but not in Python**
- Add the missing module to `hiddenimports` in the .spec file
- Rebuild with `pyinstaller -y rfi_desktop_app_stargate.spec`

**WebDriver not found**
- Ensure WebDrivers folder is in `datas` section of .spec file
- Verify msedgedriver.exe is in the WebDrivers folder

**Config file not found**
- The exe looks for config_rfi.json in the same directory
- Use "Edit Config" button to create/modify configuration

**Network drive access issues**
- Ensure target machines can access the configured `rfiresponsefolderpath`
- Use UNC paths (\\server\share) rather than mapped drives when possible

### Debugging Steps

1. **Check exe contents**:
   ```powershell
   # List bundled files
   dir "dist\rfi_desktop_app_stargate\_internal\" /s
   ```

2. **Run with console output** (for debugging):
   - Temporarily set `console=True` in the .spec file
   - Rebuild to see any runtime errors

3. **Test individual components**:
   ```powershell
   # Test script execution directly
   python rfi_response.py 20251027
   
   # Test GUI without script execution  
   python rfi_desktop_app_stargate.py
   ```

## Version History

- **v1.0**: Original version with subprocess calls
- **v1.1**: Fixed Python dependency issue with in-process execution
  - Removed external Python requirement
  - Added missing dependencies to PyInstaller spec
  - Enhanced error handling and output capture

## Support

For issues with the deployment:
1. Verify all dependencies are installed per requirements.txt
2. Test the script runs independently: `python rfi_response.py [date]`  
3. Check PyInstaller build logs for missing modules
4. Ensure target machine has network access to configured paths