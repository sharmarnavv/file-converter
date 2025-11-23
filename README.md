# PPT to PDF Converter

A simple command-line tool that converts PowerPoint files to PDF using LibreOffice.

## What You Need

1. **Python 3.8+** - Make sure Python is installed
2. **LibreOffice** - Download from https://www.libreoffice.org/download/
3. **tqdm** - Installed automatically for progress bars

## Installation

```bash
# Clone or download this project
git clone https://github.com/yourusername/ppt-to-pdf-cli.git
cd ppt-to-pdf-cli

# Install it
pip install .
```

## How to Use

**Convert one file:**
```bash
ppt2pdf presentation.pptx
```

**Convert all files in a folder:**
```bash
ppt2pdf /path/to/folder/
```

**Save to a different location:**
```bash
ppt2pdf presentation.pptx --output /path/to/output/
```

**Search subfolders too:**
```bash
ppt2pdf /path/to/folder/ --recursive
```

**Check if LibreOffice is installed:**
```bash
ppt2pdf --check
```

## Options

- `--output` or `-o` - Where to save the PDFs
- `--recursive` or `-r` - Also check subfolders
- `--workers` or `-w` - How many files to convert at once (default: all CPU cores)
- `--verbose` or `-v` - Show detailed progress
- `--check` - Test if LibreOffice is installed
- `--help` or `-h` - Show help message

## Common Issues

**"LibreOffice not found"**
- Make sure LibreOffice is installed
- Run `ppt2pdf --check` to test

**"No files found"**
- Check if your folder has .ppt or .pptx files
- Try adding `--recursive` to search subfolders

**"Permission denied"**
- Make sure you can write to the output folder
- Try a different output location with `--output`

## Running Tests

```bash
pip install -e ".[dev]"
python -m pytest tests/
```

## Project Structure

```
ppt-to-pdf-cli/
├── src/              # Main code
├── tests/            # Tests
├── main.py           # Run this
└── README.md         # This file
```
