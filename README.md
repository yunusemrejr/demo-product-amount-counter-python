# Professional License Counter v2.0

A modern, professional desktop application for counting and analyzing software licenses from Excel spreadsheets.

## Features

### 🎨 Modern UI
- **CustomTkinter** interface with dark/light mode support
- Professional design with intuitive layout
- Responsive and user-friendly

### 📊 Advanced Analytics
- Real-time license counting with regex pattern matching
- Visual statistics dashboard with key metrics
- Interactive charts and graphs (bar charts, pie charts)
- Detailed breakdown of all license types

### 💾 Export Capabilities
- **CSV Export**: Simple tabular data export
- **JSON Export**: Structured data with full metadata
- **PDF Reports**: Professional formatted reports with tables and styling

### 🔍 Smart Features
- **Search History**: Quick access to previous searches
- **Recent Files**: Fast file selection from recent documents
- **Auto-save Settings**: Preferences persist between sessions
- **Multi-tab Interface**: Organized results, visualizations, and details

### 🎯 Core Functionality
- Pattern matching for license formats (e.g., "4x app name")
- Case-insensitive search
- Support for multiple license entries per cell
- Row-by-row tracking with detailed match information

## Installation

### Prerequisites
- Python 3.8 or higher
- pip package manager

### Install Dependencies

```bash
pip install -r requirements.txt
```

Required packages:
- `openpyxl` - Excel file handling
- `customtkinter` - Modern UI framework
- `matplotlib` - Data visualization
- `reportlab` - PDF generation
- `Pillow` - Image processing

## Usage

### Running the Application

```bash
python main.py
```

### How to Use

1. **Select a File**: Click "Select File" to choose an Excel spreadsheet
2. **Enter License Type**: Type the license name you want to search for (e.g., "app", "demo")
3. **Search**: Click "Search" or press Enter to perform the search
4. **View Results**: 
   - **Results Tab**: See matching entries and counts
   - **Visualization Tab**: View charts and graphs
   - **Details Tab**: See all license types found
5. **Export**: Choose CSV, JSON, or PDF format to export your results

### Excel File Format

The application expects Excel files with license data in the first column, formatted like:
```
4x example app, 2x popcorn app
5x demo app, 1x unknown app
3x solid
```

Pattern format: `[number]x [license name]`

## Features in Detail

### Statistics Dashboard
- **Total Licenses**: Sum of all matched licenses
- **Matches Found**: Number of rows containing the search term
- **Unique Types**: Count of different license types in the file

### Visualization
- **Bar Chart**: Top 10 license types by count
- **Pie Chart**: Distribution of license types

### Export Formats

#### CSV Export
Simple two-column format:
```csv
License Type,Count
example app,4
demo app,5
```

#### JSON Export
Structured data with metadata:
```json
{
  "query": "app",
  "file": "demo-sheet.xlsx",
  "timestamp": "2026-02-27 10:30:00",
  "total_licenses": 12,
  "matches_found": 3,
  "all_licenses": {...}
}
```

#### PDF Report
Professional formatted report including:
- Search metadata
- Summary statistics
- Detailed license breakdown table
- Styled with colors and formatting

### Settings Persistence
The application automatically saves:
- Search history (last 10 searches)
- Recent files (last 5 files)
- Appearance mode preference

Settings are stored in: `~/.license_counter_settings.json`

## Keyboard Shortcuts
- **Enter**: Execute search (when in search field)
- **Ctrl+Q**: Quit application (standard)

## Appearance Modes
- **Dark Mode**: Default, easy on the eyes
- **Light Mode**: Traditional bright interface
- **System**: Follows your OS theme

## Technical Details

### Architecture
- **Object-Oriented Design**: Clean class-based structure
- **Event-Driven**: Responsive UI with callback handlers
- **Modular**: Separated concerns for search, display, and export

### Pattern Matching
Uses regex pattern: `(\d+)x\s*{query}\b`
- Matches number followed by 'x'
- Flexible whitespace handling
- Word boundary detection
- Case-insensitive matching

### Error Handling
- File validation
- Excel format verification
- User-friendly error messages
- Graceful degradation

## Troubleshooting

### Common Issues

**"No module named 'customtkinter'"**
```bash
pip install customtkinter
```

**"Failed to read Excel file"**
- Ensure file is a valid .xlsx or .xls format
- Check file is not corrupted
- Verify file is not open in another program

**Charts not displaying**
- Ensure matplotlib is installed
- Check that data exists in the file

## Version History

### v2.0 (Current)
- Complete UI redesign with CustomTkinter
- Added data visualization
- Export to CSV, JSON, PDF
- Search history and recent files
- Dark/light mode support
- Statistics dashboard
- Multi-tab interface

### v1.0 (Original)
- Basic Tkinter interface
- Simple license counting
- File dialog selection

## License
This project is provided as-is for license management and analysis purposes.

## Support
For issues or questions, please refer to the application's built-in help or documentation.

---

**Made with ❤️ using Python and CustomTkinter**
