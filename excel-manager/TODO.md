# Excel Workbook Manager - Development TODO

## ✅ Completed (Phase 1-4)

### Phase 1: Core Infrastructure
- [x] Project structure setup (index.html, css/, js/, libs/)
- [x] HTML skeleton with all required sections
- [x] Modern CSS styling with variables and gradients
- [x] GSAP animation integration
- [x] Library CDN links (SheetJS full, Handsontable, HyperFormula, FileSaver, GSAP)

### Phase 2: Basic Functionality
- [x] Workbook creation from scratch
- [x] File import functionality
- [x] File export functionality
- [x] Sheet management (add, delete, switch)
- [x] Handsontable integration for spreadsheet UI
- [x] Inline cell editing

### Phase 3: Data Generation
- [x] Pseudo-data generator module
- [x] First Name / Last Name generation
- [x] Email generation with custom domain
- [x] **NEW: Email mode options (Replace Entire vs Replace Name Only)**
- [x] Institution names
- [x] Date generation
- [x] Boolean values
- [x] Phone numbers
- [x] Addresses
- [x] Dynamic form based on selected options

### Phase 4: Crosswalk & Advanced Features
- [x] Crosswalk panel (hidden until data loaded)
- [x] Source/Target sheet selection
- [x] Column mapping visualization
- [x] Formula generation (VLOOKUP, XLOOKUP, INDEX/MATCH)
- [x] Crosswalk sheet creation
- [x] Random row selection modal
- [x] Copy/Move row actions
- [x] Statistics dashboard
- [x] Toast notifications with GSAP animations
- [x] Modal system with animations

### Phase 5: UI/UX Polish
- [x] Modern gradient backgrounds
- [x] Button hover effects with shine animation
- [x] Card hover effects
- [x] Smooth transitions throughout
- [x] Responsive design
- [x] Sticky sidebar
- [x] Empty states
- [x] Loading states
- [x] **NEW: Radio buttons for email mode selection**
- [x] **NEW: Email options section with hint text**

---

## 🔄 Current Phase: Phase 6 - Performance & Optimization

### Performance Improvements
- [ ] Implement virtual scrolling optimization for large datasets
- [ ] Add lazy loading for sheets
- [ ] Optimize memory usage for large workbooks
- [ ] Add progress indicators for long operations
- [ ] Implement debouncing for auto-save features

### Enhanced Crosswalk Features
- [ ] Support for multiple key columns
- [ ] Bidirectional crosswalk creation
- [ ] Preview crosswalk results before creating sheet
- [ ] Custom formula builder
- [ ] **Dynamic column detection from imported data**
- [ ] **Map pseudo-data columns to existing spreadsheet columns**

### Data Import Enhancements
- [ ] Better handling of merged cells
- [ ] Preserve more formatting on import
- [ ] Support for .csv import/export
- [ ] Batch import multiple files

---

## 📋 Future Phases

### Phase 7: Advanced Features
- [ ] Conditional formatting rules
- [ ] Data validation rules
- [ ] Chart creation and embedding
- [ ] Pivot table support
- [ ] Macro recording (limited)
- [ ] Template system

### Phase 8: Collaboration & Export
- [ ] Export to CSV, PDF
- [ ] Print preview and print styles
- [ ] Share workbook state via URL parameters
- [ ] Export crosswalk documentation

### Phase 9: Quality of Life
- [ ] Undo/Redo stack
- [ ] Search and replace across sheets
- [ ] Find/Filter functionality
- [ ] Column sorting
- [ ] Data deduplication tools
- [ ] Bulk operations

### Phase 10: Offline Enhancement
- [ ] Service Worker for complete offline capability
- [ ] Local library caching strategy
- [ ] IndexedDB for larger dataset storage
- [ ] Background sync for queued exports

---

## 🐛 Known Issues

1. **File:// Protocol Security**: Some browsers may show security warnings when opening local files. This is normal behavior and the app functions correctly.

2. **Large Datasets**: Performance may degrade with very large datasets (>10,000 rows). Consider splitting into multiple sheets.

3. **Complex Formatting**: Some Excel formatting (conditional formatting, complex formulas) may not be fully preserved on import/export.

4. **Browser Memory Limits**: Browser-based processing is limited by available memory. Very large files may cause slowdowns.

---

## 🎯 Next Priority Items

1. **Dynamic Column Detection**: When importing a workbook, analyze the columns and present them as customization options in the generate panel
2. **Column Mapping UI**: Allow users to map pseudo-data columns to existing columns for targeted data generation
3. **Performance Profiling**: Add tools to identify bottlenecks with large datasets
4. **Local Library Option**: Provide option to download libraries to libs/ folder for complete offline usage

---

## 📝 Technical Notes

### Library Versions (CDN)
- SheetJS: 0.18.5 (xlsx.full.min.js)
- Handsontable: 13.1.0
- HyperFormula: 2.3.0
- FileSaver: 2.0.5
- GSAP: 3.12.5

### Browser Compatibility Targets
- Chrome 80+
- Firefox 75+
- Edge 80+
- Safari 13+

### Key Design Decisions
- No build step required - pure HTML/CSS/JS
- CDN libraries with browser caching for offline use
- Modular JavaScript architecture
- CSS custom properties for theming
- GSAP for all animations (consistent feel)

---

Last Updated: $(date)
