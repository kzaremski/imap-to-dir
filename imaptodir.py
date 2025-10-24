'''
    Konstantin Zaremski
    19 Feb. 2024

    LICENSE
        MIT License

        Copyright (c) 2024 Konstantin Zaremski

        Permission is hereby granted, free of charge, to any person obtaining a copy
        of this software and associated documentation files (the "Software"), to deal
        in the Software without restriction, including without limitation the rights
        to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
        copies of the Software, and to permit persons to whom the Software is
        furnished to do so, subject to the following conditions:

        The above copyright notice and this permission notice shall be included in all
        copies or substantial portions of the Software.

        THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
        IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
        FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
        AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
        LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
        OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
        SOFTWARE.
'''

import re
import sys
import time
import json
import logging
from pathlib import Path
from email import message_from_bytes
from email.utils import parsedate_to_datetime
from datetime import datetime
from typing import Optional, Dict, Set
import configparser
from dataclasses import dataclass, asdict

from imapclient import IMAPClient
from imapclient.exceptions import IMAPClientError
from textual.app import App, ComposeResult
from textual.containers import Container, Vertical, Horizontal
from textual.widgets import Header, Footer, Static, ProgressBar, Button, Log, Label
from textual.binding import Binding


# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('imaptodir.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


@dataclass
class DownloadStats:
    """Track download statistics"""
    total_folders: int = 0
    processed_folders: int = 0
    total_messages: int = 0
    downloaded_messages: int = 0
    skipped_messages: int = 0
    failed_messages: int = 0
    current_folder: str = ""


class Config:
    """Configuration manager with validation"""

    def __init__(self, config_file: str = 'config.ini'):
        self.config_file = config_file
        self.config = configparser.ConfigParser()

    def load(self) -> Dict[str, str]:
        """Load and validate configuration"""
        if not Path(self.config_file).exists():
            raise FileNotFoundError(
                f"Configuration file '{self.config_file}' not found. "
                "Please create it with [DEFAULT] section containing: "
                "server, username, password"
            )

        self.config.read(self.config_file)

        # Validate required fields
        required_fields = ['server', 'username', 'password']
        missing_fields = [
            field for field in required_fields
            if field not in self.config['DEFAULT']
        ]

        if missing_fields:
            raise ValueError(
                f"Missing required configuration fields: {', '.join(missing_fields)}"
            )

        return {
            'server': self.config['DEFAULT']['server'],
            'username': self.config['DEFAULT']['username'],
            'password': self.config['DEFAULT']['password'],
            'port': self.config['DEFAULT'].getint('port', 993),
            'use_ssl': self.config['DEFAULT'].getboolean('use_ssl', True),
            'output_dir': self.config['DEFAULT'].get('output_dir', './output'),
            'max_retries': self.config['DEFAULT'].getint('max_retries', 3),
            'retry_delay': self.config['DEFAULT'].getfloat('retry_delay', 2.0)
        }


class ResumeTracker:
    """Track downloaded messages to enable resume capability"""

    def __init__(self, tracking_file: str = '.download_state.json'):
        self.tracking_file = Path(tracking_file)
        self.downloaded: Set[str] = set()
        self.load()

    def load(self):
        """Load tracking state from file"""
        if self.tracking_file.exists():
            try:
                with open(self.tracking_file, 'r') as f:
                    data = json.load(f)
                    self.downloaded = set(data.get('downloaded', []))
                logger.info(f"Loaded {len(self.downloaded)} previously downloaded messages")
            except Exception as e:
                logger.warning(f"Could not load tracking file: {e}")
                self.downloaded = set()

    def save(self):
        """Save tracking state to file"""
        try:
            with open(self.tracking_file, 'w') as f:
                json.dump({'downloaded': list(self.downloaded)}, f)
        except Exception as e:
            logger.error(f"Could not save tracking file: {e}")

    def mark_downloaded(self, folder: str, message_id: int):
        """Mark a message as downloaded"""
        key = f"{folder}:{message_id}"
        self.downloaded.add(key)

    def is_downloaded(self, folder: str, message_id: int) -> bool:
        """Check if a message was already downloaded"""
        key = f"{folder}:{message_id}"
        return key in self.downloaded

    def clear(self):
        """Clear all tracking data"""
        self.downloaded.clear()
        if self.tracking_file.exists():
            self.tracking_file.unlink()


class IMAPDownloader:
    """Robust IMAP email downloader with retry logic"""

    def __init__(self, config: Dict[str, str], stats: DownloadStats, tracker: ResumeTracker):
        self.config = config
        self.stats = stats
        self.tracker = tracker
        self.server: Optional[IMAPClient] = None
        self.should_stop = False

    def connect(self) -> bool:
        """Connect to IMAP server with retry logic"""
        max_retries = self.config['max_retries']
        retry_delay = self.config['retry_delay']

        for attempt in range(max_retries):
            try:
                logger.info(f"Connecting to {self.config['server']}... (attempt {attempt + 1}/{max_retries})")

                self.server = IMAPClient(
                    self.config['server'],
                    port=self.config['port'],
                    use_uid=True,
                    ssl=self.config['use_ssl'],
                    timeout=30
                )

                self.server.login(self.config['username'], self.config['password'])
                logger.info("Successfully connected to IMAP server")
                return True

            except IMAPClientError as e:
                logger.error(f"IMAP error on attempt {attempt + 1}: {e}")
                if attempt < max_retries - 1:
                    time.sleep(retry_delay * (2 ** attempt))  # Exponential backoff
                else:
                    logger.error("Max retries reached, connection failed")
                    return False
            except Exception as e:
                logger.error(f"Unexpected error connecting: {e}")
                if attempt < max_retries - 1:
                    time.sleep(retry_delay * (2 ** attempt))
                else:
                    return False

        return False

    def disconnect(self):
        """Safely disconnect from IMAP server"""
        if self.server:
            try:
                self.server.logout()
                logger.info("Disconnected from IMAP server")
            except Exception as e:
                logger.warning(f"Error during disconnect: {e}")
            finally:
                self.server = None

    def get_folders(self) -> list:
        """Get list of all IMAP folders"""
        if not self.server:
            raise RuntimeError("Not connected to IMAP server")

        try:
            folders = [str(folder[2]) for folder in self.server.list_folders()]
            folders.sort()
            return folders
        except Exception as e:
            logger.error(f"Error getting folder list: {e}")
            raise

    def sanitize_filename(self, filename: str) -> str:
        """Sanitize filename to be filesystem-safe"""
        # Replace invalid characters
        filename = re.sub(r'[/\\?%*:|"<>\x7F\x00-\x1F]', '-', filename)
        # Limit length
        if len(filename) > 200:
            filename = filename[:200]
        return filename

    def download_message(self, folder_name: str, message_id: int, output_dir: Path) -> bool:
        """Download a single message with error handling"""
        max_retries = 3

        for attempt in range(max_retries):
            try:
                # Fetch message
                response = self.server.fetch(message_id, ['RFC822', 'INTERNALDATE'])

                if message_id not in response:
                    logger.warning(f"Message {message_id} not found in response")
                    return False

                message_data = response[message_id]
                rfc822_data = message_data[b'RFC822']
                internal_date = message_data[b'INTERNALDATE']

                # Parse email using email library
                email_message = message_from_bytes(rfc822_data)

                # Extract metadata
                subject = email_message.get('Subject', 'No Subject')
                if subject:
                    # Decode any encoded subject
                    from email.header import decode_header
                    decoded_parts = decode_header(subject)
                    subject = ''.join(
                        part.decode(encoding or 'utf-8') if isinstance(part, bytes) else part
                        for part, encoding in decoded_parts
                    )

                # Format date
                try:
                    date_str = internal_date.strftime('%Y-%m-%d_%H-%M-%S')
                except:
                    date_str = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')

                # Create filename
                subject_short = subject[:50] + '...' if len(subject) > 50 else subject
                filename = f"{subject_short} [{date_str}].eml"
                filename = self.sanitize_filename(filename)

                # Handle duplicates
                output_path = output_dir / filename
                counter = 1
                while output_path.exists():
                    base_name = f"{subject_short} [{date_str}]_{counter}.eml"
                    filename = self.sanitize_filename(base_name)
                    output_path = output_dir / filename
                    counter += 1

                # Write email to file
                with open(output_path, 'wb') as f:
                    f.write(rfc822_data)

                # Mark as downloaded
                self.tracker.mark_downloaded(folder_name, message_id)

                return True

            except Exception as e:
                logger.warning(f"Error downloading message {message_id} (attempt {attempt + 1}/{max_retries}): {e}")
                if attempt < max_retries - 1:
                    time.sleep(1 * (2 ** attempt))  # Exponential backoff
                else:
                    logger.error(f"Failed to download message {message_id} after {max_retries} attempts")
                    return False

        return False

    def download_folder(self, folder_name: str, update_callback=None) -> Dict[str, int]:
        """Download all messages from a folder"""
        stats = {'downloaded': 0, 'skipped': 0, 'failed': 0, 'total': 0}

        try:
            # Skip Gmail system folder
            if folder_name == "[Gmail]":
                logger.info(f"Skipping system folder: {folder_name}")
                return stats

            # Create output directory
            output_dir = Path(self.config['output_dir']) / folder_name
            output_dir.mkdir(parents=True, exist_ok=True)

            # Select folder
            try:
                self.server.select_folder(folder_name, readonly=True)
            except Exception as e:
                logger.error(f"Error selecting folder '{folder_name}': {e}")
                return stats

            # Get all message IDs
            try:
                message_ids = self.server.search(['ALL'])
            except Exception as e:
                logger.error(f"Error searching folder '{folder_name}': {e}")
                return stats

            stats['total'] = len(message_ids)
            logger.info(f"Found {stats['total']} messages in '{folder_name}'")

            # Download each message
            for idx, message_id in enumerate(message_ids):
                if self.should_stop:
                    logger.info("Download stopped by user")
                    break

                # Check if already downloaded
                if self.tracker.is_downloaded(folder_name, message_id):
                    stats['skipped'] += 1
                    if update_callback:
                        update_callback(idx + 1, stats['total'], stats)
                    continue

                # Download message
                if self.download_message(folder_name, message_id, output_dir):
                    stats['downloaded'] += 1
                else:
                    stats['failed'] += 1

                # Update progress
                if update_callback:
                    update_callback(idx + 1, stats['total'], stats)

                # Save progress periodically
                if (idx + 1) % 10 == 0:
                    self.tracker.save()

            # Final save
            self.tracker.save()

        except Exception as e:
            logger.error(f"Error processing folder '{folder_name}': {e}")

        return stats

    def stop(self):
        """Signal to stop downloading"""
        self.should_stop = True


class IMAPToDir(App):
    """TUI application for IMAP email archiving"""

    CSS = """
    Screen {
        background: $surface;
    }

    #stats-container {
        dock: top;
        height: auto;
        background: $boost;
        padding: 1;
        margin-bottom: 1;
    }

    #progress-container {
        dock: top;
        height: auto;
        padding: 1;
        margin-bottom: 1;
    }

    #log-container {
        height: 1fr;
    }

    #controls {
        dock: bottom;
        height: auto;
        padding: 1;
        background: $boost;
    }

    .stat-row {
        height: auto;
        margin-bottom: 1;
    }

    .stat-label {
        width: 1fr;
        content-align: left middle;
    }

    ProgressBar {
        margin: 1 0;
    }

    Button {
        margin: 0 1;
    }
    """

    BINDINGS = [
        Binding("q", "quit", "Quit", show=True),
        Binding("s", "stop", "Stop", show=True),
        Binding("c", "clear_log", "Clear Log", show=False),
    ]

    def __init__(self):
        super().__init__()
        self.stats = DownloadStats()
        self.config = None
        self.downloader = None
        self.tracker = ResumeTracker()

    def compose(self) -> ComposeResult:
        """Create UI components"""
        yield Header(show_clock=True)

        with Container(id="stats-container"):
            yield Label("IMAP to Directory - Email Archive Tool", classes="stat-label")
            with Horizontal(classes="stat-row"):
                yield Label("", id="status-label", classes="stat-label")
            with Horizontal(classes="stat-row"):
                yield Label("", id="folder-label", classes="stat-label")
            with Horizontal(classes="stat-row"):
                yield Label("", id="message-label", classes="stat-label")
            with Horizontal(classes="stat-row"):
                yield Label("", id="stats-label", classes="stat-label")

        with Container(id="progress-container"):
            yield Label("Folder Progress:", classes="stat-label")
            yield ProgressBar(id="folder-progress", total=100, show_eta=False)
            yield Label("Message Progress:", classes="stat-label")
            yield ProgressBar(id="message-progress", total=100, show_eta=True)

        with Container(id="log-container"):
            yield Log(id="log", auto_scroll=True)

        with Horizontal(id="controls"):
            yield Button("Start Download", id="start-btn", variant="success")
            yield Button("Stop", id="stop-btn", variant="error", disabled=True)
            yield Button("Clear Progress", id="clear-btn", variant="warning")

        yield Footer()

    def on_mount(self) -> None:
        """Initialize when app starts"""
        self.log_message("Application started")
        self.log_message("Loading configuration...")

        try:
            config_manager = Config()
            self.config = config_manager.load()
            self.log_message(f"✓ Configuration loaded from config.ini")
            self.log_message(f"  Server: {self.config['server']}:{self.config['port']}")
            self.log_message(f"  Username: {self.config['username']}")
            self.log_message(f"  Output: {self.config['output_dir']}")
            self.update_status("Ready")

            # Show resume info if available
            if len(self.tracker.downloaded) > 0:
                self.log_message(f"  Resume: Found {len(self.tracker.downloaded)} previously downloaded messages")

        except Exception as e:
            self.log_message(f"✗ Configuration error: {e}", level="ERROR")
            self.update_status("Configuration Error")

    def log_message(self, message: str, level: str = "INFO"):
        """Add message to log"""
        log_widget = self.query_one("#log", Log)
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_widget.write_line(f"[{timestamp}] {message}")

        # Also log to file
        if level == "ERROR":
            logger.error(message)
        elif level == "WARNING":
            logger.warning(message)
        else:
            logger.info(message)

    def update_status(self, status: str):
        """Update status label"""
        label = self.query_one("#status-label", Label)
        label.update(f"Status: {status}")

    def update_folder_info(self, current: int, total: int, folder_name: str = ""):
        """Update folder progress"""
        label = self.query_one("#folder-label", Label)
        label.update(f"Folder: {current}/{total} - {folder_name}")

        progress = self.query_one("#folder-progress", ProgressBar)
        progress.update(total=total, progress=current)

    def update_message_info(self, current: int, total: int):
        """Update message progress"""
        label = self.query_one("#message-label", Label)
        label.update(f"Messages: {current}/{total}")

        progress = self.query_one("#message-progress", ProgressBar)
        progress.update(total=max(total, 1), progress=current)

    def update_stats_info(self, downloaded: int, skipped: int, failed: int):
        """Update statistics"""
        label = self.query_one("#stats-label", Label)
        label.update(f"Downloaded: {downloaded} | Skipped: {skipped} | Failed: {failed}")

    def on_button_pressed(self, event: Button.Pressed) -> None:
        """Handle button clicks"""
        button_id = event.button.id

        if button_id == "start-btn":
            self.start_download()
        elif button_id == "stop-btn":
            self.stop_download()
        elif button_id == "clear-btn":
            self.clear_progress()

    def action_stop(self) -> None:
        """Handle stop action"""
        self.stop_download()

    def action_clear_log(self) -> None:
        """Clear the log"""
        log_widget = self.query_one("#log", Log)
        log_widget.clear()

    async def start_download(self):
        """Start the download process"""
        if not self.config:
            self.log_message("Cannot start: Configuration not loaded", "ERROR")
            return

        # Disable start button, enable stop button
        start_btn = self.query_one("#start-btn", Button)
        stop_btn = self.query_one("#stop-btn", Button)
        start_btn.disabled = True
        stop_btn.disabled = False

        self.log_message("="*60)
        self.log_message("Starting download process...")
        self.update_status("Connecting...")

        # Create downloader
        self.downloader = IMAPDownloader(self.config, self.stats, self.tracker)

        # Connect to server
        if not self.downloader.connect():
            self.log_message("Failed to connect to IMAP server", "ERROR")
            self.update_status("Connection Failed")
            start_btn.disabled = False
            stop_btn.disabled = True
            return

        self.log_message("✓ Connected to IMAP server")
        self.update_status("Getting folders...")

        # Get folders
        try:
            folders = self.downloader.get_folders()
            self.log_message(f"✓ Found {len(folders)} folders")

            # Display folder structure
            self.log_message("\nFolder structure:")
            for folder in folders:
                depth = folder.count('/') + folder.count('\\')
                indent = "  " * depth
                name = folder.split('/')[-1] if '/' in folder else folder.split('\\')[-1] if '\\' in folder else folder
                self.log_message(f"  {indent}{name}")

            self.log_message("")

        except Exception as e:
            self.log_message(f"Failed to get folders: {e}", "ERROR")
            self.downloader.disconnect()
            self.update_status("Error")
            start_btn.disabled = False
            stop_btn.disabled = True
            return

        # Download from each folder
        total_downloaded = 0
        total_skipped = 0
        total_failed = 0

        for idx, folder_name in enumerate(folders):
            if self.downloader.should_stop:
                break

            self.update_status(f"Processing folders...")
            self.update_folder_info(idx + 1, len(folders), folder_name)
            self.log_message(f"\nProcessing folder: {folder_name}")

            def update_progress(current, total, stats):
                self.update_message_info(current, total)
                self.update_stats_info(
                    total_downloaded + stats['downloaded'],
                    total_skipped + stats['skipped'],
                    total_failed + stats['failed']
                )

            folder_stats = self.downloader.download_folder(folder_name, update_progress)

            total_downloaded += folder_stats['downloaded']
            total_skipped += folder_stats['skipped']
            total_failed += folder_stats['failed']

            self.log_message(
                f"  Completed: {folder_stats['downloaded']} downloaded, "
                f"{folder_stats['skipped']} skipped, {folder_stats['failed']} failed"
            )

        # Disconnect
        self.downloader.disconnect()

        # Final summary
        self.log_message("")
        self.log_message("="*60)
        self.log_message("DOWNLOAD COMPLETE")
        self.log_message(f"Total messages downloaded: {total_downloaded}")
        self.log_message(f"Total messages skipped: {total_skipped}")
        self.log_message(f"Total messages failed: {total_failed}")
        self.log_message("="*60)

        self.update_status("Complete")
        start_btn.disabled = False
        stop_btn.disabled = True

    def stop_download(self):
        """Stop the download process"""
        if self.downloader:
            self.log_message("Stopping download...", "WARNING")
            self.downloader.stop()
            self.update_status("Stopping...")

    def clear_progress(self):
        """Clear progress tracking"""
        self.log_message("Clearing download progress...", "WARNING")
        self.tracker.clear()
        self.log_message("Progress cleared. Next download will start fresh.")


def main():
    """Main entry point"""
    app = IMAPToDir()
    app.run()


if __name__ == "__main__":
    main()
