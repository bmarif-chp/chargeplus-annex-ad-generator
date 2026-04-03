# ChargePlus Annex Generator

A PyQt5-based application for generating PDF annexes from Excel data using customizable templates.

## Features

- GUI interface built with PyQt5
- PDF template processing and generation
- Excel data integration with pandas
- Embedded file support for templates and data
- Date handling and form processing

## Setup

### Prerequisites

- Python 3.9 or higher
- [uv](https://docs.astral.sh/uv/) package manager

### Installation

1. Clone the repository:
   ```bash
   git clone <repository-url>
   cd chargeplus-annex-generator
   ```

2. Install dependencies:
   ```bash
   uv sync
   ```

## Usage

### Running the Application

```bash
uv run python src/main.py
```

### Building Executable

1. Embed files (if needed):
   ```bash
   uv run python scripts/embed_files.py
   ```

2. Build with PyInstaller:
   ```bash
   pyinstaller --noconsole --onefile --add-data "src/embedded_files.py;." src/main.py
   ```

## Project Structure

```
├── src/                    # Source code
│   ├── main.py            # Main application
│   └── embedded_files.py  # Generated embedded assets
├── data/                  # Data files
│   ├── data.xlsx         # Excel data source
│   └── PM_log.xlsx       # Project management log
├── templates/             # Template files
│   ├── current/          # Active PDF templates
│   └── assets/           # Images, logos, signatures
├── scripts/              # Build and utility scripts
│   └── embed_files.py    # File embedding utility
├── output/               # Generated output files
└── README.md            # This file
```