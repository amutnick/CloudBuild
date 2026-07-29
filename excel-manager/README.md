# Excel Workbook Manager

A powerful, browser-based Excel workbook manager that creates, modifies, imports, and exports Excel workbooks entirely offline (after initial CDN load). No server, Node.js, npm, Python, or frameworks required.

![Excel Workbook Manager](https://img.shields.io/badge/version-1.0.0-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## ✨ Features

### 📊 Workbook Management
- **Create new workbooks** from scratch
- **Import existing Excel files** (.xlsx, .xls)
- **Export workbooks** as .xlsx files
- **Multi-sheet support** with easy navigation
- **Add/delete sheets** with custom configurations

### 🎲 Pseudo-Data Generation
Generate realistic test data with customizable options:
- **First Name** & **Last Name** (80+ first names, 60+ last names)
- **E-Mail** with customizable domain (e.g., change to `company.com`)
- **Institution** (30+ universities worldwide)
- **Dates** (random dates within configurable range)
- **Boolean values** (true/false)
- **Phone numbers** (formatted US style)
- **Addresses** (complete street addresses)

### 🔗 Crosswalk Mapping
Create relationships between sheets with automatic formula generation:
- **VLOOKUP** formulas
- **XLOOKUP** formulas (Excel 365+)
- **INDEX/MATCH** formulas
- **Column mapping** interface
- **Cascade updates** across linked sheets

### 📝 Spreadsheet Editor
- **Inline cell editing** with Handsontable
- **Context menu** for common operations
- **Auto-sync** changes to workbook
- **Row/column headers** for easy navigation
- **Auto-wrap text** for better readability

### 🎯 Random Row Selection
- Select random rows from any sheet
- **Copy** selected rows to new sheet
- **Move** selected rows (removes from original)
- Configurable sample size

### 💻 Technical Features
- **100% offline capable** after initial CDN cache
- **Works with file:// protocol** - no server needed
- **No frameworks** - pure vanilla JavaScript
- **Modern CSS** with custom properties
- **Responsive design** for various screen sizes
- **Keyboard shortcuts** (Ctrl+S to export, ESC to close modals)
- **Toast notifications** for user feedback

## 🚀 Quick Start

### Installation
No installation required! Simply:

1. Download or clone this repository
2. Open `index.html` in your web browser
3. Start creating and managing Excel workbooks

### Usage

#### Creating a New Workbook
1. Click **"New Workbook"** button
2. An empty workbook with one sheet is created

#### Generating Pseudo-Data
1. Use the sidebar form to configure data options:
   - Enter sheet name
   - Set number of rows (1-10,000)
   - Check desired fields (First Name, Last Name, E-Mail, etc.)
   - Customize email domain if needed
2. Click **"Generate Sheet"**
3. Data is generated and added to your workbook

#### Importing Existing Workbooks
1. Click **"Import Workbook"**
2. Select an `.xlsx` or `.xls` file
3. All sheets are loaded and displayed in the sidebar

#### Editing Data
1. Click on any cell in the spreadsheet
2. Type to edit
3. Changes auto-save to the workbook

#### Creating Crosswalks
1. Ensure you have at least 2 sheets with data
2. In the Crosswalk Mapping panel:
   - Select source sheet
   - Select target sheet
   - Map columns using dropdowns
   - Choose formula type (VLOOKUP, XLOOKUP, INDEX/MATCH)
3. Click **"Create Crosswalk Sheet"**
4. A new sheet with formulas linking the data is created

#### Selecting Random Rows
1. Click **"Select Random Rows"**
2. Configure:
   - Number of rows to select
   - Action (Copy or Move)
   - New sheet name
3. Click **"Select Rows"**

#### Exporting
1. Click **"Export Workbook"**
2. File downloads as `.xlsx`
3. Open in Excel, Google Sheets, or compatible software

## 📁 Project Structure

```
excel-manager/
├── index.html              # Main application entry point
├── css/
│   └── style.css          # Modern CSS styling
├── js/
│   ├── app.js             # Main application logic
│   └── data-generator.js  # Pseudo-data generation module
├── libs/                   # Optional local library storage
├── README.md              # This file
└── TODO.md                # Development roadmap
```

## 🛠️ Technical Stack

| Technology | Purpose |
|------------|---------|
| HTML5 | Semantic markup |
| CSS3 | Modern styling with custom properties |
| Vanilla JavaScript (ES6+) | Application logic |
| SheetJS (XLSX) | Excel parsing and writing |
| Handsontable | Spreadsheet UI component |
| HyperFormula | Formula evaluation engine |
| FileSaver.js | File download handling |
| Google Fonts (Inter) | Typography |

## ⚙️ Configuration Options

### Pseudo-Data Generator

| Option | Description | Default |
|--------|-------------|---------|
| Sheet Name | Name for the generated sheet | Sheet1 |
| Number of Rows | How many rows to generate | 100 |
| First Name | Include first names | ✓ |
| Last Name | Include last names | ✓ |
| E-Mail | Include email addresses | ✓ |
| Email Domain | Domain for email addresses | example.com |
| Institution | Include institution names | ✓ |
| Dates | Include random dates | ✓ |
| Boolean Values | Include true/false values | ☐ |
| Phone | Include phone numbers | ☐ |
| Address | Include full addresses | ☐ |

### Crosswalk Formulas

| Formula Type | Excel Version | Description |
|--------------|---------------|-------------|
| VLOOKUP | All versions | Classic vertical lookup |
| XLOOKUP | Excel 365+ | Modern, more flexible lookup |
| INDEX/MATCH | All versions | Powerful combination for lookups |

## 🌐 Browser Compatibility

| Browser | Version | Status |
|---------|---------|--------|
| Chrome | 80+ | ✅ Fully Supported |
| Firefox | 75+ | ✅ Fully Supported |
| Edge | 80+ | ✅ Fully Supported |
| Safari | 13+ | ✅ Fully Supported |
| Opera | 67+ | ✅ Fully Supported |

## 🔒 Privacy & Security

- **100% Client-Side**: All processing happens in your browser
- **No Server**: No data is sent to any server
- **No Tracking**: No analytics or tracking scripts
- **Offline Capable**: Works without internet after initial load
- **File Protocol Safe**: Designed to work with `file://` protocol

## ⚠️ Limitations

- **Memory**: Large datasets (10,000+ rows) may impact browser performance
- **Formulas**: Written to Excel file but evaluated when opened in Excel
- **Macros**: VBA macros are not supported
- **Charts**: Chart creation not yet implemented
- **Real-time Collaboration**: Single-user only

## 📋 Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| `Ctrl + S` | Export workbook |
| `ESC` | Close modal dialogs |
| `Ctrl + N` | Create new workbook (future) |
| `Ctrl + O` | Import workbook (future) |

## 🐛 Troubleshooting

### Issue: File won't import
**Solution**: Ensure the file is a valid `.xlsx` or `.xls` format. Older `.xls` files may have limited support.

### Issue: Export doesn't work
**Solution**: Check browser pop-up blocker settings. The download may be blocked.

### Issue: Slow performance with large datasets
**Solution**: Try reducing the number of rows or columns. Consider splitting data across multiple sheets.

### Issue: Formulas don't calculate
**Solution**: Formulas are written to the file but calculated when opened in Excel or compatible software.

### Issue: App doesn't load offline
**Solution**: Clear browser cache and reload the page while online first to cache the CDN libraries.

## 🗺️ Roadmap

See [TODO.md](./TODO.md) for the complete development roadmap.

### Upcoming Features (Phase 15)
- [ ] Conditional formatting rules UI
- [ ] Data validation rules
- [ ] Chart creation
- [ ] Pivot tables
- [ ] Undo/redo stack
- [ ] Search and replace
- [ ] Column sorting/filtering UI

## 🤝 Contributing

This is a standalone tool designed for offline use. If you find bugs or have suggestions:

1. Check the TODO.md for planned features
2. Test thoroughly with different Excel files
3. Report issues with detailed steps to reproduce

## 📄 License

MIT License - Feel free to use, modify, and distribute.

## 🙏 Acknowledgments

- [SheetJS](https://sheetjs.com/) - Excel parsing and writing
- [Handsontable](https://handsontable.com/) - Spreadsheet component
- [HyperFormula](https://hyperformula.handsontable.com/) - Formula engine
- [FileSaver.js](https://github.com/eligrey/FileSaver.js) - File saving

---

**Created with ❤️ for offline productivity**

For questions or support, open an issue on the repository.
