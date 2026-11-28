#!/usr/bin/env python3
"""
Draft Watermark - Cross-platform Word to PDF converter with DRAFT watermark
Watches input folder and automatically converts documents as they're added.
Works on macOS and Windows.
"""

import os
import sys
import json
import time
import logging
import argparse
import platform
import subprocess
import threading
from pathlib import Path
from io import BytesIO

# Logging setup — writes to ~/Library/Logs/DraftWatermark.log
_LOG_PATH = Path.home() / "Library" / "Logs" / "DraftWatermark.log"
try:
    _LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
except Exception:
    pass
logging.basicConfig(
    filename=str(_LOG_PATH),
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)

# Third-party imports
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# Cross-platform GUI
import tkinter as tk
from tkinter import messagebox, filedialog

# Platform detection
SYSTEM = platform.system()  # 'Darwin' (macOS), 'Windows', or 'Linux'

# Config file location
CONFIG_FILE = Path.home() / ".draft_watermark_config.json"

# Default folders
DEFAULT_INPUT = Path.home() / "Desktop" / "Draft Watermark Input"
DEFAULT_OUTPUT = Path.home() / "Desktop" / "Draft Watermark Output"


def get_libreoffice_path():
    """Get LibreOffice executable path based on OS"""
    if SYSTEM == "Darwin":  # macOS
        paths = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"
        ]
    elif SYSTEM == "Windows":
        paths = [
            Path(os.environ.get("PROGRAMFILES", "C:/Program Files")) / "LibreOffice/program/soffice.exe",
            Path(os.environ.get("PROGRAMFILES(X86)", "C:/Program Files (x86)")) / "LibreOffice/program/soffice.exe",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Programs/LibreOffice/program/soffice.exe",
        ]
    else:  # Linux
        paths = [
            Path("/usr/bin/soffice"),
            Path("/usr/lib/libreoffice/program/soffice"),
        ]

    for path in paths:
        if Path(path).exists():
            return str(path)
    return None


def show_notification(title, message):
    """Show system notification (cross-platform)"""
    if SYSTEM == "Darwin":
        subprocess.run([
            'osascript', '-e',
            f'display notification "{message}" with title "{title}"'
        ], capture_output=True)
    elif SYSTEM == "Windows":
        try:
            from win10toast import ToastNotifier
            toaster = ToastNotifier()
            toaster.show_toast(title, message, duration=3, threaded=True)
        except ImportError:
            pass  # Notifications not available
    # Linux: could use notify-send if available


def show_error(title, message):
    """Show error dialog"""
    if SYSTEM == "Darwin":
        subprocess.run([
            'osascript', '-e',
            f'display alert "{title}" message "{message}" as critical'
        ], capture_output=True)
    else:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(title, message)
        root.quit()
        root.destroy()


def show_info(title, message):
    """Show info dialog"""
    if SYSTEM == "Darwin":
        subprocess.run([
            'osascript', '-e',
            f'display alert "{title}" message "{message}"'
        ], capture_output=True)
    else:
        root = tk.Tk()
        root.withdraw()
        messagebox.showinfo(title, message)
        root.quit()
        root.destroy()


def ask_text(prompt, default=""):
    """Ask user for text input"""
    if SYSTEM == "Darwin":
        script = f'''
        set userInput to display dialog "{prompt}" default answer "{default}" buttons {{"Cancel", "OK"}} default button "OK"
        return text returned of userInput
        '''
        result = subprocess.run(['osascript', '-e', script], capture_output=True, text=True)
        return result.stdout.strip() if result.returncode == 0 else None
    else:
        root = tk.Tk()
        root.withdraw()
        from tkinter import simpledialog
        answer = simpledialog.askstring("Input", prompt, initialvalue=default)
        root.quit()
        root.destroy()
        return answer


def choose_folder(title, initial_dir=None):
    """Show folder picker dialog"""
    if SYSTEM == "Darwin":
        script = f'''
        set defaultPath to POSIX file "{initial_dir or Path.home()}" as alias
        try
            set chosenFolder to choose folder with prompt "{title}" default location defaultPath
            return POSIX path of chosenFolder
        on error
            return ""
        end try
        '''
        result = subprocess.run(['osascript', '-e', script], capture_output=True, text=True)
        folder = result.stdout.strip()
        if folder:
            return Path(folder)
        return None
    else:
        root = tk.Tk()
        root.withdraw()
        folder = filedialog.askdirectory(title=title, initialdir=initial_dir)
        root.quit()
        root.destroy()
        if folder and folder.strip():
            return Path(folder)
        return None


def choose_location_and_name(purpose, default_name):
    """Ask user to pick location and name for a new folder"""
    if SYSTEM == "Darwin":
        # First ask where to put the folder
        script = f'''
        set defaultPath to POSIX file "{Path.home() / "Desktop"}" as alias
        try
            set chosenFolder to choose folder with prompt "Where do you want the {purpose} folder?" default location defaultPath
            return POSIX path of chosenFolder
        on error
            return ""
        end try
        '''
        result = subprocess.run(['osascript', '-e', script], capture_output=True, text=True)
        parent = result.stdout.strip()
        if not parent:
            return None

        # Then ask for folder name
        name = ask_text(f"Name for your {purpose} folder:", default_name)
        if not name:
            return None

        return Path(parent) / name
    else:
        # For Windows/Linux, just use folder picker
        return choose_folder(f"Choose {purpose} folder")


def load_config():
    """Load saved folder preferences"""
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, 'r') as f:
                config = json.load(f)
                return {
                    'input': Path(config.get('input_folder', str(DEFAULT_INPUT))),
                    'output': Path(config.get('output_folder', str(DEFAULT_OUTPUT)))
                }
        except Exception:
            pass
    return None


def save_config(input_folder, output_folder):
    """Save folder preferences"""
    config = {
        'input_folder': str(input_folder),
        'output_folder': str(output_folder)
    }
    with open(CONFIG_FILE, 'w') as f:
        json.dump(config, f)


def setup_folders():
    """First-run setup: ask user to choose where to put folders"""
    show_info(
        "Welcome to Draft Watermark!",
        "Choose where to create your folders.\n\nTwo folders will be created:\n• Watermark Input\n• Watermark Output"
    )

    # Ask where to put the folders
    location = choose_folder(
        "Choose where to create Watermark Input and Watermark Output folders",
        initial_dir=str(Path.home() / "Desktop")
    )
    if not location:
        show_error("Setup Cancelled", "No location selected. Please run the app again.")
        sys.exit(0)

    # Create folders with fixed names
    input_folder = location / "Watermark Input"
    output_folder = location / "Watermark Output"

    input_folder.mkdir(parents=True, exist_ok=True)
    output_folder.mkdir(parents=True, exist_ok=True)

    save_config(input_folder, output_folder)

    show_info(
        "Setup Complete!",
        f"Created in {location.name}:\n• Watermark Input\n• Watermark Output\n\nDrop Word docs in Watermark Input."
    )

    return input_folder, output_folder


def get_folders():
    """Get input/output folders, running setup if needed"""
    config = load_config()

    if config is None:
        return setup_folders()

    input_folder = config['input']
    output_folder = config['output']

    input_folder.mkdir(parents=True, exist_ok=True)
    output_folder.mkdir(parents=True, exist_ok=True)

    return input_folder, output_folder


def convert_to_pdf(input_path, output_dir):
    """Convert Word doc to PDF using LibreOffice"""
    soffice = get_libreoffice_path()

    if not soffice:
        show_error(
            "LibreOffice Not Found",
            "Please install LibreOffice to convert documents.\n\n"
            "Download from: https://www.libreoffice.org/download/"
        )
        return None

    try:
        subprocess.run([
            soffice,
            '--headless',
            '--convert-to', 'pdf',
            '--outdir', str(output_dir),
            str(input_path)
        ], check=True, capture_output=True, timeout=120)

        # LibreOffice outputs with same name but .pdf extension
        pdf_path = output_dir / f"{input_path.stem}.pdf"
        if pdf_path.exists():
            return pdf_path
        return None

    except subprocess.TimeoutExpired:
        logging.error(f"Timeout converting {input_path.name}")
        return None
    except Exception as e:
        logging.exception(f"Error converting {input_path.name}: {e}")
        return None


def create_watermark_page(width, height):
    """Create a watermark overlay for one page"""
    packet = BytesIO()
    can = canvas.Canvas(packet, pagesize=(width, height))

    can.setFont("Helvetica-Bold", 72)
    can.setFillColorRGB(0.5, 0.5, 0.5, alpha=0.2)

    can.saveState()
    can.translate(width/2, height/2)
    can.rotate(45)
    can.drawCentredString(0, 0, "DRAFT")
    can.restoreState()

    can.save()
    packet.seek(0)
    return PdfReader(packet).pages[0]


def add_watermark(input_pdf, output_pdf):
    """Add DRAFT watermark to odd pages of PDF"""
    try:
        reader = PdfReader(input_pdf)
        writer = PdfWriter()

        for page_num, page in enumerate(reader.pages, start=1):
            if page_num % 2 == 1:  # Odd pages only
                media_box = page.mediabox
                width = float(media_box.width)
                height = float(media_box.height)

                watermark = create_watermark_page(width, height)
                page.merge_page(watermark)

            writer.add_page(page)

        with open(output_pdf, 'wb') as f:
            writer.write(f)

        return True
    except Exception as e:
        logging.exception(f"Error adding watermark: {e}")
        return False


def process_document(doc_path, input_folder, output_folder):
    """Process a single document: convert to PDF and add watermark"""
    logging.info(f"Processing: {doc_path.name}")

    # Convert to PDF (temporary, in input folder)
    temp_pdf = convert_to_pdf(doc_path, input_folder)

    if not temp_pdf:
        logging.error(f"Failed to convert: {doc_path.name}")
        return False

    # Add watermark and save to output folder
    final_pdf = output_folder / f"{doc_path.stem}_DRAFT.pdf"

    if add_watermark(temp_pdf, final_pdf):
        # Clean up temp PDF
        temp_pdf.unlink(missing_ok=True)

        # Move original to trash/recycle bin
        try:
            if SYSTEM == "Darwin":
                subprocess.run([
                    'osascript', '-e',
                    f'tell application "Finder" to delete (POSIX file "{doc_path}" as alias)'
                ], check=True, capture_output=True)
            elif SYSTEM == "Windows":
                from send2trash import send2trash
                send2trash(str(doc_path))
            else:
                doc_path.unlink()  # Linux: just delete
        except Exception as e:
            logging.exception(f"Could not move to trash: {e}")
            doc_path.unlink(missing_ok=True)

        logging.info(f"Created: {final_pdf.name}")
        show_notification("Draft Watermark", f"Converted: {doc_path.name}")
        return True

    return False


class DocumentHandler(FileSystemEventHandler):
    """Watches for new Word documents and processes them"""

    def __init__(self, input_folder, output_folder):
        self.input_folder = input_folder
        self.output_folder = output_folder
        self.queue = []
        self.in_flight = set()  # paths currently queued or being processed
        self.processing = False
        self.lock = threading.Lock()

    def on_created(self, event):
        if event.is_directory:
            return
        self._enqueue(event.src_path)

    def on_moved(self, event):
        if event.is_directory:
            return
        self._enqueue(event.dest_path)

    def _enqueue(self, raw_path):
        path = Path(raw_path)

        # Check if it's a Word document (case-insensitive)
        if path.suffix.lower() not in ['.doc', '.docx']:
            return

        # Skip Word lock files
        if path.name.startswith('~$'):
            return

        # Skip dotfiles like .DS_Store
        if path.name.startswith('.'):
            return

        # Add to queue (dedupe against queue + in-flight set)
        with self.lock:
            if str(path) in self.in_flight:
                return
            self.in_flight.add(str(path))
            self.queue.append(path)
            logging.info(f"Enqueued: {path.name}")

        # Start processing if not already running
        self._start_processing()

    def _start_processing(self):
        with self.lock:
            if self.processing:
                return
            self.processing = True

        # Process queue in background thread
        thread = threading.Thread(target=self._process_queue)
        thread.daemon = True
        thread.start()

    def _process_queue(self):
        while True:
            # Get next file from queue
            with self.lock:
                if not self.queue:
                    self.processing = False
                    return
                path = self.queue.pop(0)

            # Wait for file to finish copying
            time.sleep(1)

            # Process the file
            try:
                if path.exists():
                    process_document(path, self.input_folder, self.output_folder)
            except Exception:
                logging.exception(f"Unhandled error processing {path}")
            finally:
                with self.lock:
                    self.in_flight.discard(str(path))


def process_existing_documents(input_folder, output_folder):
    """Process any documents already in the input folder"""
    doc_files = list(input_folder.glob("*.docx")) + list(input_folder.glob("*.doc"))
    doc_files = [f for f in doc_files if not f.name.startswith("~$")]

    for doc_file in doc_files:
        process_document(doc_file, input_folder, output_folder)

    return len(doc_files)


def run_watcher(input_folder, output_folder):
    """Run the folder watcher silently in background"""

    # Set up folder watcher
    event_handler = DocumentHandler(input_folder, output_folder)
    observer = Observer()
    observer.schedule(event_handler, str(input_folder), recursive=False)

    # Enqueue any pre-existing files (dropped while watcher was down)
    try:
        for fname in os.listdir(str(input_folder)):
            full = os.path.join(str(input_folder), fname)
            if (os.path.isfile(full)
                    and fname.lower().endswith(('.doc', '.docx'))
                    and not fname.startswith('~$')
                    and not fname.startswith('.')):
                logging.info(f"Found pre-existing file at startup: {fname}")
                event_handler._enqueue(full)
    except Exception:
        logging.exception("Error scanning input folder at startup")

    observer.start()

    # Periodic folder sweep — safety net for when FSEvents silently stops
    # (e.g. after Mac sleep/wake). Re-enqueues any .doc/.docx in the input
    # folder every 30s. _enqueue dedupes via in_flight set, and successfully
    # processed files are moved to Trash, so this is safe and idempotent.
    def _periodic_sweep():
        while True:
            try:
                time.sleep(30)
                for fname in os.listdir(str(input_folder)):
                    full = os.path.join(str(input_folder), fname)
                    if (os.path.isfile(full)
                            and fname.lower().endswith(('.doc', '.docx'))
                            and not fname.startswith('~$')
                            and not fname.startswith('.')):
                        event_handler._enqueue(full)
            except Exception:
                logging.exception("Periodic sweep error")

    sweep_thread = threading.Thread(target=_periodic_sweep, daemon=True, name="periodic-sweep")
    sweep_thread.start()
    logging.info("Periodic sweep thread started (30s interval)")

    show_notification("Draft Watermark", "Running in background. Drop Word docs in input folder.")

    # Run silently
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()

    observer.join()


def main(headless=False):
    """Main entry point"""
    logging.info(f"Draft Watermark starting (headless={headless})")

    # Check for LibreOffice
    if not get_libreoffice_path():
        logging.error("LibreOffice not found")
        if not headless:
            show_error(
                "LibreOffice Required",
                "Draft Watermark requires LibreOffice to convert documents.\n\n"
                "Please install it from:\nhttps://www.libreoffice.org/download/"
            )
        sys.exit(1)

    # Get or create folders
    if headless:
        # In headless mode, refuse to run first-run setup (would hang on dialog).
        config = load_config()
        if config is None:
            logging.error("No config found and running headless; cannot launch setup dialogs. Exiting.")
            sys.exit(1)
        input_folder = config['input']
        output_folder = config['output']
        input_folder.mkdir(parents=True, exist_ok=True)
        output_folder.mkdir(parents=True, exist_ok=True)
    else:
        input_folder, output_folder = get_folders()

    logging.info(f"Input folder: {input_folder}")
    logging.info(f"Output folder: {output_folder}")

    # Start watching
    if not headless:
        show_notification("Draft Watermark", "Watching for documents...")
    try:
        run_watcher(input_folder, output_folder)
    except Exception:
        logging.exception("run_watcher crashed")
        raise


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run watcher without GUI dialogs/notifications (for launchd)",
    )
    args = parser.parse_args()
    try:
        main(headless=args.headless)
    except Exception:
        logging.exception("Fatal error in main")
        raise
