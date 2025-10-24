# imap-to-dir

A robust, TUI-based tool for archiving IMAP email accounts to local directories with standard EML message files.

![Version](https://img.shields.io/badge/version-2.0-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## Features

### Core Functionality
- **Complete Email Archival**: Downloads all emails from every IMAP folder
- **EML Format**: Saves emails in standard `.eml` format (RFC822), compatible with all email clients
- **Folder Structure Preservation**: Mirrors IMAP folder hierarchy in local filesystem
- **Gmail Support**: Automatically detects and handles Gmail-specific folders

### Reliability Features
- **Comprehensive Error Handling**: Gracefully handles network issues, server errors, and edge cases
- **Automatic Retry Logic**: Exponential backoff retry for failed connections and downloads
- **Resume Capability**: Automatically resumes interrupted downloads without re-downloading existing messages
- **Progress Tracking**: Saves download state every 10 messages to prevent data loss
- **Duplicate Handling**: Intelligently handles duplicate filenames
- **Connection Timeout**: Prevents indefinite hangs with configurable timeouts

### User Experience
- **Professional TUI**: Beautiful text-based user interface built with Textual
- **Real-time Progress**: Live progress bars for folders and messages
- **Detailed Statistics**: Track downloaded, skipped, and failed messages
- **Interactive Controls**: Start, stop, and manage downloads with buttons and keyboard shortcuts
- **Comprehensive Logging**: File and screen logging for debugging and auditing

## Installation

### Requirements
- Python 3.8 or higher
- pip (Python package manager)

### Install Dependencies

```bash
pip3 install -r requirements.txt
```

This will install:
- `imapclient` - IMAP protocol client
- `textual` - Modern TUI framework
- `email-validator` - Email validation utilities

## Configuration

### Create Configuration File

Copy the example configuration file and edit it with your IMAP settings:

```bash
cp config.ini.example config.ini
```

Edit `config.ini`:

```ini
[DEFAULT]
# IMAP server settings
server = imap.gmail.com
port = 993
use_ssl = true

# Account credentials
username = your-email@gmail.com
password = your-app-password

# Output settings
output_dir = ./output

# Retry settings
max_retries = 3
retry_delay = 2.0
```

### Configuration Options

| Option | Description | Default |
|--------|-------------|---------|
| `server` | IMAP server hostname | (required) |
| `port` | IMAP server port | `993` |
| `use_ssl` | Use SSL/TLS encryption | `true` |
| `username` | IMAP account username | (required) |
| `password` | IMAP account password | (required) |
| `output_dir` | Output directory path | `./output` |
| `max_retries` | Maximum connection retry attempts | `3` |
| `retry_delay` | Initial retry delay in seconds | `2.0` |

### Gmail Setup

For Gmail accounts, you need to use an **App Password** instead of your regular password:

1. Enable 2-factor authentication on your Google account
2. Go to [Google App Passwords](https://myaccount.google.com/apppasswords)
3. Generate a new app password for "Mail"
4. Use this password in `config.ini`

## Usage

### Run the Application

```bash
python3 imaptodir.py
```

### TUI Interface

The application presents a comprehensive text-based interface:

```
┌─────────────────────────────────────────────────────────────┐
│ IMAP to Directory - Email Archive Tool                      │
│ Status: Ready                                                │
│ Folder: 0/10                                                 │
│ Messages: 0/100                                              │
│ Downloaded: 0 | Skipped: 0 | Failed: 0                      │
├─────────────────────────────────────────────────────────────┤
│ Folder Progress:                                             │
│ ▓▓▓▓▓▓▓▓▓░░░░░░░░░░░░░░░░░░░░░░░░░ 30%                    │
│ Message Progress:                                            │
│ ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓░░░░░░░░░░░░░░░░ 60% ETA: 2m 34s        │
├─────────────────────────────────────────────────────────────┤
│ [Log Window]                                                 │
│ [12:34:56] Application started                               │
│ [12:34:57] ✓ Configuration loaded                           │
│ [12:34:58] ✓ Connected to IMAP server                       │
│ [12:34:59] Processing folder: INBOX                          │
└─────────────────────────────────────────────────────────────┘
│ [Start Download] [Stop] [Clear Progress]                    │
└─────────────────────────────────────────────────────────────┘
```

### Keyboard Shortcuts

- **Q** - Quit application
- **S** - Stop current download
- **C** - Clear log (hidden binding)

### Button Controls

- **Start Download** - Begin downloading emails from all folders
- **Stop** - Gracefully stop the current download process
- **Clear Progress** - Reset resume tracking (start fresh on next run)

## Resume Capability

The application automatically tracks downloaded messages in `.download_state.json`. If the download is interrupted:

1. Simply restart the application
2. Click "Start Download"
3. Already-downloaded messages will be **skipped**
4. Download continues from where it left off

To start completely fresh:
- Click **Clear Progress** button, or
- Delete `.download_state.json` file

## Output Structure

Downloaded emails are organized as:

```
output/
├── INBOX/
│   ├── Meeting Tomorrow [2024-02-19_14-30-00].eml
│   ├── Project Update [2024-02-19_15-45-12].eml
│   └── ...
├── Sent/
│   ├── Re- Budget Proposal [2024-02-18_09-15-30].eml
│   └── ...
└── Archive/
    └── 2023/
        ├── Old Email [2023-05-10_11-20-00].eml
        └── ...
```

### Filename Format

```
Subject [YYYY-MM-DD_HH-MM-SS].eml
```

- Subject truncated to 50 characters if longer
- Special characters sanitized for filesystem compatibility
- Duplicate filenames handled with counter suffix: `_1`, `_2`, etc.

## Logging

The application maintains dual logging:

- **Screen Log**: Visible in TUI interface
- **File Log**: Written to `imaptodir.log`

Log file includes timestamps, levels, and detailed error information for troubleshooting.

## Error Handling

The application handles various error scenarios:

- **Connection Failures**: Automatic retry with exponential backoff
- **Network Timeouts**: 30-second timeout with retry logic
- **Authentication Errors**: Clear error messages with suggestions
- **Missing Folders**: Gracefully skip inaccessible folders
- **Corrupted Messages**: Log error and continue with next message
- **Disk Space Issues**: Proper error reporting
- **Encoding Problems**: Fallback handling for non-UTF8 content

## Troubleshooting

### Connection Failed

**Problem**: Cannot connect to IMAP server

**Solutions**:
- Verify server hostname and port in `config.ini`
- Check internet connection
- Ensure firewall allows IMAP connections (port 993)
- For Gmail, verify app password is correct

### Authentication Failed

**Problem**: Login credentials rejected

**Solutions**:
- Double-check username and password
- For Gmail, use App Password (not regular password)
- Verify 2FA is enabled for Gmail
- Check if account has IMAP access enabled

### Missing Messages

**Problem**: Some messages not downloaded

**Solutions**:
- Check `imaptodir.log` for specific errors
- Verify messages exist in IMAP account
- Try clearing progress and re-downloading folder

### Application Hangs

**Problem**: Application stops responding

**Solutions**:
- Wait for timeout (30 seconds)
- Press 'S' to stop download
- Check network connection
- Review log file for errors

## Advanced Usage

### Custom Output Directory

Specify a custom output location in `config.ini`:

```ini
output_dir = /path/to/backup/location
```

### Selective Folder Download

Currently downloads all folders. To download specific folders only, you can:

1. Download all folders
2. Delete unwanted folders from output directory
3. Clear progress to re-download if needed

### Scripted/Automated Use

For automation, ensure:
- `config.ini` exists with valid credentials
- Run from cron/scheduler with full path to script
- Monitor `imaptodir.log` for errors

## Security Considerations

- **Credentials**: Store `config.ini` securely with restricted permissions
- **App Passwords**: Use app-specific passwords, not account passwords
- **SSL/TLS**: Always use `use_ssl = true` for encrypted connections
- **Backups**: Downloaded emails contain sensitive data - secure appropriately

### Secure Config File

```bash
chmod 600 config.ini
```

## Performance

- **Speed**: Depends on IMAP server and network connection
- **Memory**: Low memory footprint, processes one message at a time
- **Disk**: Ensure sufficient space for all emails
- **Network**: ~10-50 messages per second typical throughput

## Contributing

Contributions welcome! Please:

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Submit a pull request

## License

MIT License - Copyright (c) 2024 Konstantin Zaremski

See LICENSE file for full details.

## Support

- **Issues**: Report bugs via GitHub Issues
- **Questions**: Check existing issues or create new one
- **Documentation**: See this README and inline code comments

## Changelog

### Version 2.0 (2024)
- Complete rewrite with TUI interface
- Added comprehensive error handling and retry logic
- Implemented resume capability
- Added progress tracking and statistics
- Improved email parsing using standard library
- Enhanced logging and debugging features
- Better duplicate file handling
- Configurable retry settings
- Professional user interface with Textual

### Version 1.0 (2024-02-19)
- Initial release
- Basic IMAP download functionality
- Simple progress display with tqdm
