# Bill of Entry PDF Extractor

A web application to extract structured data from Indian Customs Bills of Entry PDFs and convert them to Excel format.

## Features

- 📄 Extract structured data from Bill of Entry PDFs
- 📊 Output to formatted Excel with professional layout
- 🌐 Web-based interface (Streamlit)
- 🪟 Cross-platform (Windows, macOS, Linux)
- ⚡ Fast processing with progress indication
- 📝 Automatic total calculation and number-to-words conversion
- 🖼️ Includes header image in Excel output
- 🔄 Upload, process, and download in one flow

## Installation

### Prerequisites

- Python 3.11 (64-bit recommended on Windows)
- pip (Python package installer)

### Step 1: Install Python

**Windows:**
1. Download Python from [python.org](https://www.python.org/downloads/)
2. Run the installer and check "Add Python to PATH"
3. Open Command Prompt and verify: `python --version`

**macOS:**
```bash
# Using Homebrew
brew install python3

# Or download from python.org
```

**Linux:**
```bash
sudo apt-get update
sudo apt-get install python3 python3-pip
```

### Step 2: Install Required Packages

Open terminal/command prompt and run:

```bash
pip install -r REQUIREMENTS.txt
```

Or install manually:
```bash
pip install pdfplumber openpyxl Pillow streamlit
```

## Usage

### Web Application (Recommended)

1. **Start the app:**
   ```bash
   # Windows
   streamlit run app.py
   
   # macOS/Linux
   python3 -m streamlit run app.py
   ```
   
   Or use the provided scripts:
   ```bash
   # Windows
   run.bat
   
   # macOS/Linux
   bash run.sh
   ```
   
   For Windows you can also place a desktop shortcut by running:
   ```bash
   run.bat --shortcut
   ```
   This creates `Bill of Entry Extractor.lnk` on your desktop that launches the app with the correct working directory.

2. **Browser will open automatically** with the web interface

3. **Upload your PDF:**
   - Click "Choose a PDF file"
   - Select your Bill of Entry PDF

4. **Configure output (optional):**
   - Change the output filename if needed

5. **Extract:**
   - Click "🚀 Extract Data"
   - Wait for processing

6. **Download:**
   - Click "📥 Download Excel File"
   - Save to your desired location

### Command Line (Alternative)

```bash
python pdfexcel.py "path/to/your/bill-of-entry.pdf"
```

Output: Creates `<filename>_extracted.xlsx` in the same folder

## Output Format

The application generates an Excel file with:

### Header Section
- Invoice number
- Importer details (name, address, GST/Tax No)
- Shipping details (port, container, marks, origin, packages)

### "Items" Sheet
Structured table with columns:
- **Sr No** - Serial number
- **Item** - Product name
- **Description of Goods** - Detailed description
- **Total Qty** - Quantity
- **Unit** - Unit of measurement
- **Price/USD** - Unit price
- **T. Price USD** - Total price (calculated)
- **HSN** - HSN code

### Totals Section
- **Total CIF** - Sum of all item prices
- **Total in Words** - Written amount in USD

### Professional Formatting
- Borders on all cells
- Bold headers
- Proper alignment
- Formula calculations
- Header image inclusion

## Example

1. Upload `azakta trading 1299.pdf`
2. App extracts 37 items with all details
3. Download `azakta trading 1299_extracted.xlsx`
4. Open in Excel to see formatted data

## Troubleshooting

### "No module named 'pdfplumber'"
**Solution:** Install dependencies
```bash
pip install pdfplumber openpyxl Pillow streamlit
```

### "Streamlit is not installed"
**Solution:** 
```bash
pip install streamlit
```

### Python version issue
**Solution:** Check Python version
```bash
python --version  # Should be 3.7 or higher
```

### PDF extraction fails
**Solution:** Ensure your PDF is a valid Bill of Entry from Indian Customs ICES/I system

### Browser doesn't open
**Solution:** Manually open your browser and go to:
```
http://localhost:8501
```

## Requirements

- Python 3.7+
- pdfplumber (PDF extraction)
- openpyxl (Excel generation)
- Pillow (Image processing)
- streamlit (Web interface)

## Files

- `app.py` - Streamlit web application
- `pdfexcel.py` - Core extraction engine
- `README.md` - This file
- `REQUIREMENTS.txt` - Python dependencies
- `run.bat` / `run.sh` - Launch scripts
- `image.png` - Header image for Excel output

## License

Free for personal and commercial use.

## Support

For issues or questions:
1. Ensure all dependencies are installed
2. Verify PDF is a valid Bill of Entry from Indian Customs
3. Check Python version compatibility
4. Review console output for error messages
