# Excel Workbook Manager

A powerful, offline-capable Excel workbook management application that runs entirely in your browser. Create, modify, and manipulate Excel workbooks with advanced features like pseudo-data generation, crosswalk mapping, and dynamic row selection.

## Features

### Core Functionality
- **Create Workbooks from Scratch** - Generate new Excel workbooks with custom sheets
- **Import Existing Workbooks** - Load and parse .xlsx files directly in the browser
- **Export Workbooks** - Save your work as .xlsx files
- **Multi-Sheet Management** - Add, delete, and switch between multiple sheets
- **Inline Cell Editing** - Edit data directly in the spreadsheet interface

### Pseudo-Data Generation
Generate realistic test data with customizable options:
- First Name / Last Name
- E-Mail (with options to replace entire email or just name portion)
- Custom Email Domain
- Institution Names
- Dates (random dates within range)
- Boolean Values
- Phone Numbers
- Addresses

### Crosswalk Mapping
- Create formula-based crosswalks between sheets
- Support for VLOOKUP, XLOOKUP, and INDEX/MATCH formulas
- Dynamic column mapping visualization
- Automatic formula generation

### Advanced Features
- **Random Row Selection** - Select random rows and copy/move to new sheets
- **Dynamic Column Detection** - Automatically detects columns from imported data
- **Formula Support** - Full formula calculation engine via HyperFormula
- **Statistics Dashboard** - Real-time stats on sheets, rows, and columns

## Technology Stack

### Libraries (All local - 100% offline)
- **SheetJS (xlsx.full.min.js)** - Excel file parsing and generation
- **Handsontable** - Spreadsheet UI component with virtual scrolling
- **HyperFormula** - Formula calculation engine
- **FileSaver.js** - File export functionality
- **GSAP** - Smooth animations and transitions

### No Server Required
- Runs entirely in the browser using `file://` protocol
- No Node.js, npm, Python, or any server-side dependencies
- No frameworks like React, Vue, or Angular
- Pure vanilla JavaScript with modern ES6+ features

## Installation & Usage

1. **Download/Clone** the `excel-manager` folder
2. **Open** `index.html` in any modern web browser (Chrome, Firefox, Edge, Safari)
3. **Start Using** - No installation or setup required!

### File Structure
```
excel-manager/
├── index.html          # Main application file
├── css/
│   └── style.css       # Modern CSS styling
├── js/
│   ├── app.js          # Main application logic
│   └── data-generator.js  # Pseudo-data generation
├── libs/               # (Optional) Local library storage
├── README.md           # This file
└── TODO.md             # Development roadmap
```

## Usage Guide

### Creating a New Workbook
1. Click "New Workbook" button
2. An empty workbook with one sheet will be created
3. Use the sidebar to generate pseudo-data or add sheets

### Importing an Existing Workbook
1. Click "Import Workbook"
2. Select a .xlsx file from your computer
3. All sheets and data will be loaded into the interface

### Generating Pseudo-Data
1. In the sidebar, configure your data options:
   - Sheet name
   - Number of rows
   - Data fields (First Name, Last Name, Email, etc.)
   - Email mode (Replace Entire Email vs Replace Name Only)
   - Email domain
2. Click "Generate Sheet"

### Creating Crosswalks
1. Import or create at least two sheets with data
2. The Crosswalk Panel will appear automatically
3. Select source and target sheets
4. Choose formula type (VLOOKUP, XLOOKUP, INDEX/MATCH)
5. Click "Create Crosswalk Sheet"

### Selecting Random Rows
1. Open a sheet with data
2. Click "Select Random Rows"
3. Specify number of rows and action (copy/move)
4. A new sheet will be created with selected rows

## Browser Compatibility

- Chrome 80+
- Firefox 75+
- Edge 80+
- Safari 13+

## Offline Usage

After the initial load (which fetches CDN libraries), the application works completely offline:
- Libraries are cached by the browser
- All processing happens locally
- No internet connection required for subsequent uses

## Privacy & Security

- **100% Local Processing** - No data leaves your computer
- **No Tracking** - No analytics or telemetry
- **No Server** - Nothing is uploaded anywhere
- **File Security** - Files are processed in browser memory only

## Performance Notes

- Uses `xlsx.full.min.js` for better performance with large datasets
- Virtual scrolling via Handsontable for efficient rendering
- Optimized for datasets up to 10,000 rows
- For very large files (>50MB), consider splitting into smaller workbooks

## Known Limitations

- Browser memory limits apply (typically 1-2GB depending on browser)
- Some Excel features (macros, complex formatting) may not be fully preserved
- Very large datasets may cause slower performance

## License

This project is provided as-is for educational and personal use.

## Support

For issues or questions, please check the TODO.md file for development status and planned features.
