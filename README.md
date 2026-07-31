## Excel Manager Pseudo-Data Generator (Updated: 2026-07-30)

### Current Status

- ✅ Project complete with all requested features implemented
- ✅ Sampling-Based Pseudonymization Wizard fully functional
- ✅ Ready for immediate use in the designated workspace

### Key Features Implemented (Based on User Requests)

#### 1. Manual Header Mapping Flow

- **No more auto-population**: Pseudo data generation now requires explicit user input
- **Source/Target Sheet Selection**: User selects which sheets to use for mapping
- **Manual Header Mapping**: Each header in the source sheet can be manually mapped to a target header name
- **Controlled Replacement**: Only checked columns are replaced with pseudo data

#### 2. Crosswalk with Manual Mappings

- Crosswalk now respects user-specified header mappings instead of fuzzy auto-detection
- Direct reference formulas for reliable cascading behavior
- Domain preservation formulas specifically for email columns

#### 3. Email Domain Preservation (Critical Fix)

- **preserve-domain mode** now properly extracts domains from original emails
- Crosswalk formulas automatically preserve domains from target sheet emails
- Formula: `=IFERROR(CONCATENATE(pseudo_name,"@",MID(target_email,FIND("@",target_email)+1,LEN(target_email))), fallback_domain)`
- Fallback domain uses user-specified value if no original domain exists

#### 4. Cascading Export

- Crosswalk sheet created as master data source
- All target sheets receive formulas that reference the crosswalk
- Changes in source/crosswalk propagate to all target sheets

### Project Location

- Working directory: `C:\Users\Alex.Mutnick\OneDrive - Washington State Executive Branch Agencies\OFM-Teams-OneWA Program - Training Team\State Content\Alex\Tools\Master Suite\excel-manager`
- Active file: `index.html`
- Current status: All components fully functional in live environment

### Technical Implementation

- SheetJS (XLSX) for reading and writing multi-sheet workbooks
- Handsontable 13 for spreadsheet editing UI
- HyperFormula for formula evaluation
- FileSaver.js for browser export
- CDN-based implementation (no server required)

### How It Works (New Workflow)

1. **Import Workbook** or create new sheets
2. **Select Source Sheet** in the sidebar
3. **Select Target Sheet**
4. **Review and adjust mappings** in the Header Mapping section
   - Each header shows as a checkbox + text field
   - Text field specifies what the header maps to in the target sheet
5. **Configure Email Mode** (if email columns detected):
   - `replace-all`: Replace full email with pseudo domain
   - `preserve-domain`: Keep original domain, replace first.last with pseudo names
6. **Click "Apply Pseudo Data"**:
   - Source sheet is populated with pseudo data for checked columns
   - Crosswalk sheet is created
   - Target sheet receives formulas linking to crosswalk

### Notable Implementation Details

- **Script Loading**: Fixed `.bak` extension issue in script tags
- **Header Matching**: Case-insensitive substring matching for crosswalk
- **Crosswalk Formulas**: Direct reference syntax for reliable cascading
- **State Management**: LocalStorage persistence
- **Email Preservation**: Uses Excel `MID`/`FIND`/`CONCATENATE` for broad compatibility

### Known Limitations

- No auto-expansion of crosswalk tables
- Email domain preservation requires at least one existing email in the target sheet
- Crosswalk formulas use cross-sheet references which Excel calculates automatically

### Usage Instructions

1. Open `index.html` in a modern web browser
2. Import an Excel workbook or create new sheets
3. Use the sidebar to select source and target sheets
4. Map headers manually using the checkbox + text input interface
5. Click "Apply Pseudo Data" to generate and crosswalk

### Validated On

- Date: 2026-07-30
- Environment: Windows 10/11, modern browser with Sheets support

---

## 📋 Sampling-Based Pseudonymization Wizard (NEW!)

The wizard provides a guided 10-step workflow for sampling-based pseudonymization:

### Wizard Steps

| Step | Description                                                                    |
| ---- | ------------------------------------------------------------------------------ |
| 1    | **Welcome** - Workbook must be loaded                                    |
| 2    | **Select Master Sheet** - Choose sheet and key column, set sample size N |
| 3    | **Review Samples** - View/edit sampled individuals                       |
| 4    | **Confirm Relationships** - Auto-detected sheet relationships            |
| 5    | **Select Columns** - Choose which columns to pseudonymize                |
| 6    | **Generate Pseudonyms** - Create deterministic pseudo identities         |
| 7    | **Output Mode** - Filter original OR create new workbook                 |
| 8    | **Build Crosswalk** - Create Crosswalk sheet with VLOOKUP formulas       |
| 9    | **Apply Output** - Filter sheets or create new workbook                  |
| 10   | **Validate & Export** - Verify results and download                      |

### Key Features

#### Deterministic Pseudonym Generation

- Uses seeded RNG (mulberry32 algorithm)
- Same input key always produces same pseudo values
- Seed derived from individual's unique key value

#### VLOOKUP-Based Crosswalk

- Uses VLOOKUP formulas instead of direct cell references
- Avoids #REF errors when sheets are reordered/deleted
- Formulas reference Crosswalk sheet as master data source

#### Email Domain Preservation

- **Replace All**: Full email with pseudo domain (e.g., `john.doe@example.com`)
- **Preserve Domain**: Keep original domain (e.g., `john.doe@company.com` → `alex.smith@company.com`)

#### Output Modes

- **Filter**: Keep only sampled individuals in existing sheets
- **New Workbook**: Create new workbook with only sampled data

### How to Use the Wizard

1. **Import or create a workbook** with data
2. **Click "Start Wizard"** in the sidebar
3. **Follow the 10 steps** through the wizard
4. **Export** the pseudonymized workbook at the end

### Technical Details

- **Seeded RNG**: `hashString()` → `seededRandom()` → pseudo generation
- **Crosswalk Columns**: OriginalKey, PseudoKey, Original*/Pseudo* pairs for each field
- **Cascading**: VLOOKUP formulas applied to all related sheets based on relationships
- **State Persistence**: Wizard state saved to localStorage automatically
