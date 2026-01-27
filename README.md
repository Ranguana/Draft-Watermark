# Draft Watermark

Cross-platform Word to PDF converter with automatic DRAFT watermark.

**Drop Word documents into a folder → Get watermarked PDFs automatically.**

## Features

- Watches a folder for new Word documents (.doc, .docx)
- Automatically converts to PDF using LibreOffice
- Adds "DRAFT" watermark to odd pages
- Moves originals to trash after conversion
- Works on **macOS** and **Windows**

## Requirements

- [LibreOffice](https://www.libreoffice.org/download/) (free, required for conversion)
- Python 3.8+

## Installation

### From Source

```bash
# Clone the repo
git clone https://github.com/Ranguana/Draft-Watermark.git
cd Draft-Watermark

# Install dependencies
pip install -r requirements.txt

# Run
python draft_watermark.py
```

### Pre-built Installers

Download from [Releases](https://github.com/Ranguana/Draft-Watermark/releases):
- **macOS**: `Draft-Watermark-Installer.dmg`
- **Windows**: `Draft-Watermark-Setup.exe`

## Usage

1. **First run**: Creates folders on your Desktop:
   - `Draft Watermark Input` - Drop Word docs here
   - `Draft Watermark Output` - PDFs appear here

2. **Drop a Word document** into the Input folder

3. **Get your watermarked PDF** in the Output folder

The app runs in the background and watches for new files.

## Building Installers

### macOS

```bash
pip install pyinstaller
pyinstaller --onedir --windowed --name "Draft Watermark" draft_watermark.py
```

### Windows

```bash
pip install pyinstaller
pyinstaller --onedir --windowed --name "Draft Watermark" draft_watermark.py
```

## License

MIT License - feel free to modify and distribute.
