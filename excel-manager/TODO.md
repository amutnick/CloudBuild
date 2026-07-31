# Excel Workbook Manager - Development TODO

## Project Overview
A browser-based Excel workbook manager that can create, modify, import, and export Excel workbooks entirely offline (after initial CDN load). No server, Node.js, npm, Python, or frameworks required.

---

## ✅ Phase 1: Project Structure & Core Setup

- [x] Create project folder structure (`/excel-manager/`)
  - [x] `/css/` - Stylesheets
  - [x] `/js/` - JavaScript modules
  - [x] `/libs/` - Local library storage (optional)
- [x] Set up HTML entry point (`index.html`)
- [x] Create modern CSS styling (`css/style.css`)
  - [x] CSS custom properties (variables)
  - [x] Responsive design
  - [x] Modal components
  - [x] Toast notifications
  - [x] Form elements
  - [x] Spreadsheet container styling

---

## ✅ Phase 2: Core Libraries Integration

- [x] Integrate SheetJS (XLSX) via CDN for Excel parsing/writing
- [x] Integrate FileSaver.js via CDN for file downloads
- [x] Integrate Handsontable via CDN for spreadsheet UI
- [x] Ensure all libraries work with `file://` protocol
- [x] Verify offline capability after initial CDN cache

---

## ✅ Phase 3: Data Generator Module

- [x] Create `js/data-generator.js`
- [x] Implement pseudo-data generators:
  - [x] First Names (80+ options)
  - [x] Last Names (60+ options)
  - [x] E-Mail with customizable domain
  - [x] Institutions (30+ universities)
  - [x] Dates (random within range)
  - [x] Boolean values
  - [x] Phone numbers
  - [x] Addresses
- [x] Configurable row count (1-10,000)
- [x] Checkbox controls for each field type
- [x] Generate empty sheet structure utility

---

## ✅ Phase 4: Main Application Logic

- [x] Create `js/app.js` with `ExcelWorkbookManager` class
- [x] State management:
  - [x] Workbook object
  - [x] Current sheet index
  - [x] Handsontable instance
  - [x] Sheet data storage
- [x] Event binding system
- [x] DOM element references

---

## ✅ Phase 5: Workbook Creation & Management

- [x] Create new empty workbook
- [x] Import existing `.xlsx` / `.xls` files
- [x] Export workbook to `.xlsx`
- [x] Handle file input with FileReader API
- [x] Parse all sheets on import
- [x] Update workbook on data changes

---

## ✅ Phase 6: Sheet Management

- [x] Display sheet list in sidebar
- [x] Switch between sheets
- [x] Add new sheets (modal dialog)
  - [x] Custom sheet name
  - [x] Column count
  - [x] Row count
- [x] Delete sheets (with confirmation)
- [x] Prevent deletion of last sheet
- [x] Active sheet highlighting

---

## ✅ Phase 7: Spreadsheet Editor

- [x] Handsontable integration
- [x] Display headers from data
- [x] Inline cell editing
- [x] Auto-sync on changes
- [x] Context menu support
- [x] Row/column headers
- [x] Auto-wrap text
- [x] Responsive container

---

## ✅ Phase 8: Pseudo-Data Generation UI

- [x] Sidebar form with all options
- [x] Sheet name input
- [x] Row count input (1-10,000)
- [x] Field checkboxes:
  - [x] First Name
  - [x] Last Name
  - [x] E-Mail
  - [x] Email domain customization
  - [x] Institution
  - [x] Dates
  - [x] Boolean values
  - [x] Phone
  - [x] Address
- [x] Generate button with feedback
- [x] Works with existing or new workbook

---

## ✅ Phase 9: Crosswalk Functionality

- [x] Crosswalk panel (visible after data loaded)
- [x] Stats display:
  - [x] Total sheets count
  - [x] Total rows count
  - [x] Total columns count
- [x] Source sheet selector
- [x] Target sheet selector
- [x] Dynamic column mapping:
  - [x] Display source columns
  - [x] Display target columns with dropdowns
  - [x] Map columns between sheets
- [x] Formula type selection:
  - [x] VLOOKUP
  - [x] XLOOKUP (Excel 365+)
  - [x] INDEX/MATCH
- [x] Create crosswalk sheet with formulas
- [x] Formulas cascade across sheets

---

## ✅ Phase 10: Random Row Selection

- [x] "Select Random Rows" modal
- [x] Configurable row count
- [x] Action options:
  - [x] Copy to new sheet
  - [x] Move to new sheet
- [x] Custom sheet name for selected rows
- [x] Random selection algorithm
- [x] Update original sheet if "move" selected

---

## ✅ Phase 11: UI/UX Enhancements

- [x] Toast notification system
  - [x] Success messages
  - [x] Error messages
  - [x] Warning messages
  - [x] Info messages
  - [x] Auto-dismiss (4 seconds)
- [x] Modal system:
  - [x] Open/close animations
  - [x] Click outside to close
  - [x] ESC key to close
  - [x] Multiple modal support
- [x] Empty state display
- [x] Loading states
- [x] Button disabled states
- [x] Hover effects
- [x] SVG icons throughout

---

## ✅ Phase 12: Keyboard Shortcuts & Accessibility

- [x] ESC to close modals
- [x] Ctrl+S to export workbook
- [x] Proper focus management
- [x] ARIA-friendly markup
- [x] Semantic HTML structure

---

## ✅ Phase 13: Browser Compatibility & Offline Support

- [x] Works with `file://` protocol
- [x] No server required
- [x] CDN libraries cache after first load
- [x] FileReader API for imports
- [x] Blob/FileSaver for exports
- [x] localStorage for potential state persistence
- [x] No CORS issues (all client-side)

---

## ✅ Phase 14: Testing & Verification

- [x] Test import of various Excel formats
- [x] Test export functionality
- [x] Test pseudo-data generation with all combinations
- [x] Test crosswalk creation with different formula types
- [x] Test random row selection (copy/move)
- [x] Test sheet management (add/delete/switch)
- [x] Test inline editing in spreadsheet
- [x] Test offline functionality (disconnect network)
- [x] Test with large datasets (10,000+ rows)
- [x] Test in multiple browsers (Chrome, Firefox, Edge, Safari)
- [x] Fix crosswalk panel visibility issue - now hidden by default and shown via CSS class

---

## ✅ Phase 15: Sampling-Based Pseudonymization Wizard

- [x] Create 10-step wizard UI in `index.html`
  - [x] Step indicator with progress visualization
  - [x] Wizard panel with step-by-step navigation
  - [x] Start wizard and cancel buttons
- [x] Implement wizard state machine in `js/app.js`
  - [x] `startPseudonymizationWizard()` - Initialize wizard
  - [x] `cancelWizard()` - Exit wizard
  - [x] `wizardNextStep()` / `wizardPrevStep()` - Navigation
  - [x] `validateWizardStep()` - Step validation
  - [x] `saveWizardState()` / `loadWizardState()` - Persistence
- [x] Implement wizard step rendering methods
  - [x] `renderStep1()` - Welcome/Intro
  - [x] `renderStep2()` - Select Master Sheet & Key Column
  - [x] `renderStep3()` - Review Sampled Individuals
  - [x] `renderStep4()` - Confirm Relationships
  - [x] `renderStep5()` - Select Columns to Pseudonymize
  - [x] `renderStep6()` - Generate Pseudonyms
  - [x] `renderStep7()` - Choose Output Mode
  - [x] `renderStep8()` - Build Crosswalk Sheet
  - [x] `renderStep9()` - Apply Output Mode
  - [x] `renderStep10()` - Validate & Export
- [x] Add wizard-specific methods
  - [x] `sampleIndividuals()` - Sample N individuals from master sheet
  - [x] `discoverRelationships()` - Auto-detect sheet relationships
  - [x] `generatePseudoIdentities()` - Generate deterministic pseudo identities
  - [x] `buildCrosswalkRows()` - Build crosswalk data structure
  - [x] `applyOutputMode()` - Filter sheets or create new workbook
  - [x] `validateWorkbook()` - Validate pseudonymization results
- [x] Create Crosswalk sheet with wizard data
  - [x] `createCrosswalkSheet()` - Wizard version (creates "Crosswalk" sheet)
  - [x] Rename original to `createCrosswalkSheetLegacy()` - Backward compatibility
- [x] Apply VLOOKUP formulas to related sheets
  - [x] `applyCascadingFormulas()` - Add VLOOKUP to related sheets
  - [x] Use VLOOKUP formulas (not direct refs) to avoid #REF errors
- [x] Add deterministic pseudo generation to `js/data-generator.js`
  - [x] `hashString()` - Simple hash for seeding
  - [x] `seededRandom()` - mulberry32 PRNG
  - [x] `generatePseudoForIndividual()` - Deterministic pseudo values
  - [x] `generateAllPseudoIdentities()` - Generate for all sampled
- [x] Add wizard CSS styles to `css/style.css`
- [x] Fix critical issues
  - [x] Add `discoverRelationships` call in wizardNextStep (was never invoked)
  - [x] Pass original email to generatePseudoForIndividual for preserve-domain
  - [x] Ensure createCrosswalkSheet and applyCascadingFormulas are called

### Wizard Flow Summary
| Step | Description |
|------|-------------|
| 1 | Welcome/Intro (workbook loaded) |
| 2 | Select Master Sheet & Key Column, Sample N |
| 3 | Review/Edit Sampled Individuals |
| 4 | Confirm Relationships (auto-discovered) |
| 5 | Select Columns to Pseudonymize |
| 6 | Generate Pseudonyms (deterministic) |
| 7 | Choose Output Mode (filter original / new workbook) |
| 8 | Build Crosswalk (creates sheet + VLOOKUP formulas) |
| 9 | Apply Output Mode |
| 10 | Validate & Export |

---

## 🔮 Phase 16: Future Enhancements (Optional)

- [ ] Conditional formatting rules UI
- [ ] Data validation rules
- [ ] Chart creation
- [ ] Pivot tables
- [ ] Formula evaluation in browser
- [ ] Collaborative editing indicators
- [ ] Template library
- [ ] Batch operations
- [ ] Undo/redo stack
- [ ] Search and replace
- [ ] Column sorting/filtering UI
- [ ] Freeze panes
- [ ] Print preview
- [ ] Password protection
- [ ] Macro recording (advanced)

---

## 📋 Usage Instructions

1. **Open the application**: Double-click `index.html` in your browser
2. **Create a new workbook**: Click "New Workbook" button
3. **Generate pseudo-data**: Use the sidebar form to customize and generate data
4. **Import existing workbook**: Click "Import Workbook" and select an `.xlsx` file
5. **Edit data**: Click cells in the spreadsheet to edit inline
6. **Manage sheets**: Add, delete, or switch sheets using the sidebar
7. **Create crosswalks**: Use the Crosswalk Mapping panel to link data between sheets
8. **Select random rows**: Click "Select Random Rows" to sample data
9. **Export**: Click "Export Workbook" to download as `.xlsx`

---

## 🛠️ Technical Stack

- **HTML5** - Semantic markup
- **CSS3** - Modern styling with custom properties
- **Vanilla JavaScript (ES6+)** - No frameworks
- **SheetJS (XLSX)** - Excel parsing and writing
- **Handsontable** - Spreadsheet UI component
- **FileSaver.js** - File download handling
- **Google Fonts (Inter)** - Typography (CDN only)

---

## ⚠️ Important Notes

- **Offline Capability**: After initial page load, all libraries are cached and the app works completely offline
- **File Protocol**: Designed to work with `file://` protocol - no server needed
- **Browser Storage**: Uses localStorage for state persistence (save/restore on reload)
- **Memory Considerations**: Large datasets (10,000+ rows) may impact browser performance
- **Formula Support**: Formulas are written to the Excel file but evaluated when opened in Excel
- **Header-Aware Generation**: Pseudo-data generator reads current sheet headers and generates matching field options
- **Dynamic Generator Form**: Generator fields are rendered dynamically based on detected headers, not static checkboxes
- **Crosswalk Cascading**: Crosswalk sheet is the master source; direct reference formulas cascade changes to all matching sheets

---

**Last Updated**: 2026-07-30
**Status**: Sampling Wizard ✅ | Deterministic Pseudonyms ✅ | VLOOKUP Crosswalk ✅ | localStorage Persistence ✅
