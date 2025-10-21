# CASMatcher v4.1.1 Release Notes

## Overview
CASMatcher v4.1.1 introduces significant automation enhancements and improvements to streamline the IMDS report processing workflow. This release focuses on automatic standard file management and user experience improvements.

## 🆕 New Features

### 1. Automatic Standard File Synchronization
- **Latest Standard Folder System**: New `latest_standard/` folder for storing the most current standard files
- **Auto-Sync on Startup**: Program automatically copies files from `latest_standard/` to `1_Standard/` folder when launched
- **Smart File Filtering**: Automatically skips temporary files (starting with `~$`, `.tmp` files, and hidden files)
- **Real-time Status Updates**: Displays detailed sync information including file count and names

### 2. Configuration Management System
- **Config File Support**: New `config.ini` file for user-customizable settings
- **Flexible Path Configuration**: Users can specify custom paths for the latest_standard folder
- **Auto-Configuration**: Creates default config automatically if missing or corrupted
- **Portable Mode**: Works out-of-the-box with default relative paths

### 3. Enhanced User Interface
- **Complete English Interface**: All text converted from Chinese to English for international users
- **Improved Error Messages**: More detailed and user-friendly error reporting
- **Better Status Feedback**: Enhanced progress indicators and success/failure notifications

## 🔧 Technical Improvements

### Bug Fixes
- **Fixed NameError**: Resolved `exit` function issue by properly importing `sys` module
- **Fixed SameFileError**: Corrected file copying logic in upload_standards function
- **Fixed Import Issues**: Added proper `tkinter.messagebox` import statements
- **Improved Error Handling**: Enhanced exception handling throughout the application

### Code Quality
- **Better Code Organization**: Improved function structure and modularity
- **Enhanced File Operations**: More robust file copying and validation
- **Version Branding**: Updated application branding to v4.1.1

## 📁 New Folder Structure

```
CASMatcher_v4.1.1/
├── CASMatcher_v4.1.1.exe          # Main executable
├── config.ini                      # Configuration file (auto-created)
├── latest_standard/                # Store latest standard files here
├── 1_Standard/                     # Working folder (auto-synced)
├── 2_IMDS_Lists_to_be_Downloaded/ # IMDS lists to process
├── 3_Downloaded_IMDS_Report/       # Downloaded PDF reports
├── 4_Output_Result/                # Processing results
├── 5_Summary/                      # Summary reports
└── 6_DownloadFail/                # Failed downloads
```

## 🚀 How to Use New Features

### Setting Up Latest Standard Files
1. Place your newest standard files in the `latest_standard/` folder
2. Launch CASMatcher v4.1.1
3. Files will automatically sync to `1_Standard/` folder
4. Program uses the synced files for processing

### Customizing Configuration
1. Edit `config.ini` file to specify custom paths:
   ```ini
   [Paths]
   latest_standard_path = C:\Your\Custom\Path\latest_standard
   ```
2. Restart the application to apply changes

### Portable Usage
- No configuration needed for portable use
- Default `latest_standard/` folder will be created relative to the executable
- Perfect for USB drive or shared folder deployments

## 🔄 Migration from v3.1.3

### For Existing Users
1. **Backup your data**: Copy your existing `1_Standard/` folder contents
2. **Install v4.1.1**: Replace the old executable
3. **Setup latest_standard**: Create `latest_standard/` folder and add your standard files
4. **First Run**: Launch v4.1.1 - it will auto-sync your files

### What's Preserved
- All existing folder structures remain unchanged
- Original functionality is fully maintained
- No data loss or format changes
- Backward compatibility with existing workflows

## ⚙️ System Requirements
- Windows 10 or later
- No additional dependencies required (standalone executable)
- Minimum 100MB free disk space
- Network access for IMDS report downloads

## 🛠️ Configuration Options

### config.ini Settings
```ini
[Paths]
# Path to latest standard files folder
# Can be absolute or relative path
latest_standard_path = latest_standard

[Settings]
# Future configuration options will be added here
```

## 📋 Workflow Improvements

### Before v4.1.1
1. Manually copy standard files to `1_Standard/` folder
2. Remember to update files when standards change
3. Risk of using outdated standard files

### With v4.1.1
1. Place standard files in `latest_standard/` folder once
2. Program automatically uses latest versions
3. No manual file management required
4. Always working with current standards

## 🔍 Technical Details

### File Synchronization Logic
- Compares modification times between source and destination
- Only copies newer or missing files
- Preserves file attributes and timestamps
- Skips locked or in-use files gracefully

### Error Handling
- Comprehensive error messages for sync failures
- Graceful degradation if sync fails
- Detailed logging of all file operations
- User-friendly error notifications

## 🎯 Benefits of v4.1.1

1. **Reduced Manual Work**: No more manual file copying
2. **Always Current**: Automatically uses latest standard files
3. **Error Prevention**: Reduces risk of using outdated standards
4. **User Friendly**: Simplified workflow for end users
5. **Flexible Deployment**: Works in both portable and installed scenarios
6. **International Ready**: English interface for global users

## 🔮 Future Roadmap

- Enhanced configuration options
- Automatic standard file update checking
- Advanced logging and reporting features
- Integration with cloud storage services
- Multi-language support expansion

## 📞 Support

For questions, issues, or feature requests related to CASMatcher v4.1.1, please contact the development team with detailed information about your use case and any error messages encountered.

---

**Version**: 4.1.1  
**Release Date**: December 2024  
**Compatibility**: Windows 10+  
**Previous Version**: v3.1.3 