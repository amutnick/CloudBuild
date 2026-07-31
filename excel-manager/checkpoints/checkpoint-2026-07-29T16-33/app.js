/**
 * Excel Workbook Manager - Main Application
 * Handles workbook creation, import/export, sheet management, dynamic header-aware generation, and crosswalk functionality
 */

class ExcelWorkbookManager {
    constructor() {
        this.workbook = null;
        this.currentSheetIndex = 0;
        this.hotInstance = null;
        this.sheetData = {};
        this.lastPopulatedSheetCount = 0;
        this.activeCrosswalk = null;
        this.lastCrosswalkSourceSheet = '';
        
        this.elements = {
            btnNewWorkbook: document.getElementById('btnNewWorkbook'),
            btnNewFromEmpty: document.getElementById('btnNewFromEmpty'),
            btnImport: document.getElementById('btnImport'),
            btnExport: document.getElementById('btnExport'),
            btnGenerate: document.getElementById('btnGenerate'),
            btnAddSheet: document.getElementById('btnAddSheet'),
            btnDeleteSheet: document.getElementById('btnDeleteSheet'),
            btnSelectRows: document.getElementById('btnSelectRows'),
            btnCreateCrosswalk: document.getElementById('btnCreateCrosswalk'),
            fileInput: document.getElementById('fileInput'),
            sheetList: document.getElementById('sheetList'),
            spreadsheetContainer: document.getElementById('spreadsheetContainer'),
            emptyState: document.getElementById('emptyState'),
            crosswalkPanel: document.getElementById('crosswalkPanel'),
            currentSheetName: document.getElementById('currentSheetName'),
            hotContainer: document.getElementById('hotContainer'),
            toastContainer: document.getElementById('toastContainer'),
            
            genRowCount: document.getElementById('genRowCount'),
            sourceSheetForGeneration: document.getElementById('sourceSheetForGeneration'),
            targetSheetForGeneration: document.getElementById('targetSheetForGeneration'),
            headerMappingList: document.getElementById('headerMappingList'),
            manualMappingContainer: document.getElementById('manualMappingContainer'),
            genModeIndicator: document.getElementById('genModeIndicator'),
            emailDomain: document.getElementById('emailDomain'),
            emailModeGroup: document.getElementById('emailModeGroup'),
            emailDomainGroup: document.getElementById('emailDomainGroup'),
            emailMode: document.getElementById('emailMode'),
            
            sourceSheetSelect: document.getElementById('sourceSheetSelect'),
            sourceColumnList: document.getElementById('sourceColumnList'),
            targetSheetInfo: document.getElementById('targetSheetInfo'),
            formulaType: document.getElementById('formulaType'),
            crosswalkTargetInfo: document.getElementById('crosswalkTargetInfo'),
            statTotalSheets: document.getElementById('statTotalSheets'),
            statTotalRows: document.getElementById('statTotalRows'),
            statTotalCols: document.getElementById('statTotalCols'),
            
            addSheetModal: document.getElementById('addSheetModal'),
            newSheetName: document.getElementById('newSheetName'),
            newSheetCols: document.getElementById('newSheetCols'),
            newSheetRows: document.getElementById('newSheetRows'),
            btnConfirmAddSheet: document.getElementById('btnConfirmAddSheet'),
            
            selectRowsModal: document.getElementById('selectRowsModal'),
            randomRowCount: document.getElementById('randomRowCount'),
            rowAction: document.getElementById('rowAction'),
            selectedRowsSheetName: document.getElementById('selectedRowsSheetName'),
            btnConfirmSelectRows: document.getElementById('btnConfirmSelectRows'),
            pushToSheetsSection: document.getElementById('pushToSheetsSection'),
            pushSheetList: document.getElementById('pushSheetList'),
            btnPushCrosswalk: document.getElementById('btnPushCrosswalk')
        };
        
        this.init();
    }
    
    init() {
        this.bindEvents();
        this.loadInitialState();
    }
    
    bindEvents() {
        this.elements.btnNewWorkbook.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnNewFromEmpty.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnImport.addEventListener('click', () => this.elements.fileInput.click());
        this.elements.btnExport.addEventListener('click', () => this.exportWorkbook());
        this.elements.fileInput.addEventListener('change', (e) => this.handleFileImport(e));
        
        this.elements.btnGenerate.addEventListener('click', () => this.generateSheet());
        
        this.elements.btnAddSheet.addEventListener('click', () => this.openModal('addSheetModal'));
        this.elements.btnDeleteSheet.addEventListener('click', () => this.deleteCurrentSheet());
        this.elements.btnSelectRows.addEventListener('click', () => this.openModal('selectRowsModal'));
        
        this.elements.btnCreateCrosswalk.addEventListener('click', () => this.createCrosswalkSheet());
        this.elements.btnPushCrosswalk.addEventListener('click', () => this.pushCrosswalkToSheets());
        this.elements.sourceSheetSelect.addEventListener('change', () => this.updateColumnMapping());
        
        this.elements.sourceSheetForGeneration.addEventListener('change', () => this.updateGeneratorForCurrentSheet());
        this.elements.targetSheetForGeneration.addEventListener('change', () => this.updateGeneratorForCurrentSheet());
        
        this.elements.btnConfirmAddSheet.addEventListener('click', () => this.addNewSheet());
        this.elements.btnConfirmSelectRows.addEventListener('click', () => this.selectRandomRows());
        
        document.querySelectorAll('[data-modal]').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const modalId = e.target.dataset.modal;
                if (modalId) this.closeModal(modalId);
            });
        });
        
        document.querySelectorAll('.modal-overlay').forEach(overlay => {
            overlay.addEventListener('click', (e) => {
                if (e.target === overlay) {
                    this.closeModal(overlay.id);
                }
            });
        });
        
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape') {
                document.querySelectorAll('.modal-overlay.active').forEach(modal => {
                    this.closeModal(modal.id);
                });
            }
            if (e.ctrlKey && e.key === 's' && this.workbook) {
                e.preventDefault();
                this.exportWorkbook();
            }
        });
    }
    
    loadInitialState() {
        const savedState = localStorage.getItem('excelWorkbookState');
        if (savedState) {
            try {
                const state = JSON.parse(savedState);
                if (state.sheetData && Object.keys(state.sheetData).length > 0) {
                    this.sheetData = state.sheetData;
                    this.currentSheetIndex = state.currentSheetIndex || 0;
                    this.activeCrosswalk = null;
                    this.lastCrosswalkSourceSheet = '';
                    
                    this.workbook = XLSX.utils.book_new();
                    Object.keys(this.sheetData).forEach(sheetName => {
                        const ws = XLSX.utils.aoa_to_sheet(this.sheetData[sheetName]);
                        XLSX.utils.book_append_sheet(this.workbook, ws, sheetName);
                    });
                    
                    this.updateUI();
                    this.showToast('Restored previous session', 'info');
                }
            } catch (e) {
                console.log('No valid saved state found');
            }
        }
    }

    saveState() {
        if (!this.workbook || !this.sheetData) return;
        try {
            const state = {
                sheetData: this.sheetData,
                currentSheetIndex: this.currentSheetIndex,
                savedAt: Date.now()
            };
            localStorage.setItem('excelWorkbookState', JSON.stringify(state));
        } catch (e) {
            console.warn('Could not save state to localStorage:', e);
        }
    }
    
    createNewWorkbook() {
        this.workbook = XLSX.utils.book_new();
        this.sheetData = {};
        this.currentSheetIndex = 0;
        this.activeCrosswalk = null;
        this.lastCrosswalkSourceSheet = '';
        
        const initialHeaders = ["First Name", "Last Name", "E-Mail", "Institution", "Date", "Active"];
        const initialData = DataGenerator.generateEmptySheet(initialHeaders.length, 100, initialHeaders);
        this.addSheetToWorkbook('Sheet1', initialData);
        
        this.updateUI();
        this.showToast('New workbook created successfully', 'success');
        this.saveState();
    }
    
    handleFileImport(event) {
        const file = event.target.files[0];
        if (!file) return;
        
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                this.workbook = XLSX.read(data, { type: 'array', cellStyles: true });
                
                this.sheetData = {};
                this.workbook.SheetNames.forEach((sheetName) => {
                    const worksheet = this.workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    this.sheetData[sheetName] = jsonData;
                });
                
                this.currentSheetIndex = 0;
                this.activeCrosswalk = null;
                this.lastCrosswalkSourceSheet = '';
                this.updateUI();
                this.saveState();
                this.showToast(`Imported "${file.name}" successfully`, 'success');
                
                event.target.value = '';
            } catch (error) {
                console.error('Import error:', error);
                this.showToast('Error importing file. Please ensure it\'s a valid Excel file.', 'error');
            }
        };
        
        reader.onerror = () => {
            this.showToast('Error reading file', 'error');
        };
        
        reader.readAsArrayBuffer(file);
    }
    
    exportWorkbook() {
        if (!this.workbook) {
            this.showToast('No workbook to export', 'error');
            return;
        }
        
        try {
            this.syncCurrentSheetData();
            
            const wbout = XLSX.write(this.workbook, { bookType: 'xlsx', type: 'array' });
            const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            
            saveAs(blob, this.workbook.Properties?.Title || 'workbook.xlsx');
            
            this.showToast('Workbook exported successfully', 'success');
        } catch (error) {
            console.error('Export error:', error);
            this.showToast('Error exporting workbook', 'error');
        }
    }
    
    generateSheet() {
        const sourceSelect = this.elements.sourceSheetForGeneration;
        const targetSelect = this.elements.targetSheetForGeneration;
        const sourceSheet = sourceSelect.value;
        const targetSheet = targetSelect.value;
        
        if (!sourceSheet || !targetSheet) {
            this.showToast('Select both source and target sheets first', 'warning');
            return;
        }
        
        if (sourceSheet === targetSheet) {
            this.showToast('Source and target sheets must be different', 'warning');
            return;
        }
        
        const sourceData = this.sheetData[sourceSheet] || [];
        if (sourceData.length === 0 || !sourceData[0]) {
            this.showToast('Source sheet has no data', 'error');
            return;
        }
        
        const targetData = this.sheetData[targetSheet] || [];
        if (targetData.length === 0 || !targetData[0]) {
            this.showToast('Target sheet has no data', 'error');
            return;
        }
        
        const sourceHeaders = sourceData[0];
        const targetHeaders = targetData[0];
        const rowCount = parseInt(this.elements.genRowCount.value) || 100;
        
        // Get checked columns from mapping list
        const checkboxes = this.elements.headerMappingList.querySelectorAll('.gen-field-check');
        const selectedCols = [];
        checkboxes.forEach(cb => {
            if (cb.checked) {
                selectedCols.push(parseInt(cb.dataset.colIndex));
            }
        });
        
        if (selectedCols.length === 0) {
            this.showToast('Select at least one column to replace with pseudo data', 'warning');
            return;
        }
        
        // Build manual mapping from inputs
        const mappingInputs = this.elements.headerMappingList.querySelectorAll('[data-mapping-input]');
        const manualMapping = {};
        mappingInputs.forEach(input => {
            const colIdx = parseInt(input.dataset.mappingInput);
            if (selectedCols.includes(colIdx)) {
                const mappingValue = input.value.trim();
                if (mappingValue) {
                    manualMapping[colIdx] = mappingValue;
                }
            }
        });
        
        const emailMode = this.elements.emailMode.value;
        const emailDomain = this.elements.emailDomain.value.trim() || 'example.com';
        const preserveDomain = emailMode === 'preserve-domain';
        
        const options = {
            selectedCols,
            currentData: sourceData,
            emailDomain,
            emailMode,
            preserveDomain
        };
        
        // 1. Apply pseudo data to source sheet
        const updatedSourceData = DataGenerator.generateFromHeaders(sourceHeaders, rowCount, options);
        this.sheetData[sourceSheet] = updatedSourceData;
        const sourceWorksheet = XLSX.utils.aoa_to_sheet(updatedSourceData);
        this.workbook.Sheets[sourceSheet] = sourceWorksheet;
        
        // 2. Create crosswalk for target sheet using manual mapping
        if (manualMapping && Object.keys(manualMapping).length > 0) {
            this.createCrosswalkWithMapping(targetSheet, sourceSheet, manualMapping, preserveDomain, emailDomain);
        }
        
        this.renderCurrentSheet();
        this.updateStats();
        this.saveState();
        this.showToast(`Applied pseudo data to "${sourceSheet}" and updated "${targetSheet}"`, 'success');
    }
    
    createCrosswalkWithMapping(targetSheet, sourceSheet, manualMapping, preserveDomain, emailDomain) {
        const sourceData = this.sheetData[sourceSheet] || [];
        const targetData = this.sheetData[targetSheet] || [];
        
        if (sourceData.length < 2 || targetData.length < 2) return;
        
        const sourceHeaders = sourceData[0];
        const targetHeaders = targetData[0];
        
        // Create or find crosswalk sheet
        const crosswalkName = `Crosswalk_${Date.now()}`;
        this.sheetData[crosswalkName] = sourceData.map(row => [...row]);
        const crosswalkSheet = XLSX.utils.aoa_to_sheet(this.sheetData[crosswalkName]);
        XLSX.utils.book_append_sheet(this.workbook, crosswalkSheet, crosswalkName);
        
        // Find max rows between source and target
        const maxRows = Math.min(sourceData.length - 1, targetData.length - 1);
        
        // Helper to get domain from target email
        const extractDomain = (email) => {
            if (!email || typeof email !== 'string' || !email.includes('@')) return null;
            const parts = email.split('@');
            if (parts.length > 1 && parts[1].trim().length > 0) {
                return parts[1].trim();
            }
            return null;
        };
        
        // For each checked column in manualMapping
        Object.keys(manualMapping).forEach(sourceColStr => {
            const sourceCol = parseInt(sourceColStr);
            const targetHeaderName = manualMapping[sourceCol];
            
            // Find matching column in target sheet
            const targetCol = targetHeaders.findIndex(h => DataGenerator.headersMatch(h, targetHeaderName));
            if (targetCol === -1) return;
            
            const sourceColLetter = DataGenerator.columnIndexToLetter(sourceCol + 1);
            const targetColLetter = DataGenerator.columnIndexToLetter(targetCol + 1);
            
            const isEmailCol = DataGenerator.detectFieldType(sourceHeaders[sourceCol]) === 'email';
            
            for (let rowIdx = 1; rowIdx <= maxRows; rowIdx++) {
                if (isEmailCol && preserveDomain) {
                    // Preserve domain from target sheet's existing email
                    const targetEmail = targetData[rowIdx] && targetData[rowIdx][targetCol];
                    const domain = extractDomain(targetEmail);
                    if (domain) {
                        // Hardcode the domain to avoid circular reference
                        const safeDomain = domain.replace(/"/g, '""');
                        const fallbackDomain = emailDomain.replace(/^@/, '').replace(/"/g, '""');
                        const nameFormula = `LOWER('${crosswalkName}'!${sourceColLetter}${rowIdx + 1})`;
                        targetData[rowIdx][targetCol] = `=IFERROR(CONCATENATE(${nameFormula},"@","${safeDomain}"),"${fallbackDomain}")`;
                    } else {
                        // No domain in target, just use source value
                        targetData[rowIdx][targetCol] = `='${crosswalkName}'!${sourceColLetter}${rowIdx + 1}`;
                    }
                } else {
                    // Standard direct reference
                    targetData[rowIdx][targetCol] = `='${crosswalkName}'!${sourceColLetter}${rowIdx + 1}`;
                }
            }
        });
        
        this.sheetData[targetSheet] = targetData;
        const worksheet = XLSX.utils.aoa_to_sheet(targetData);
        this.workbook.Sheets[targetSheet] = worksheet;
    }
    
    addSheetToWorkbook(name, data) {
        const worksheet = XLSX.utils.aoa_to_sheet(data);
        XLSX.utils.book_append_sheet(this.workbook, worksheet, name);
        this.sheetData[name] = data;
        this.saveState();
    }
    
    updateUI() {
        if (!this.workbook || this.workbook.SheetNames.length === 0) {
            this.elements.spreadsheetContainer.style.display = 'none';
            this.elements.emptyState.style.display = 'block';
            this.elements.crosswalkPanel.classList.remove('active');
            this.elements.btnExport.disabled = true;
            this.elements.btnAddSheet.disabled = true;
            this.updateGeneratorForCurrentSheet();
            return;
        }
        
        this.elements.spreadsheetContainer.style.display = 'block';
        this.elements.emptyState.style.display = 'none';
        this.elements.crosswalkPanel.classList.add('active');
        this.elements.btnExport.disabled = false;
        this.elements.btnAddSheet.disabled = false;
        
        this.updateSheetList();
        this.updateCrosswalkPanel();
        this.renderCurrentSheet();
        this.updateStats();
        this.populateGenerationSheets();
        this.updateGeneratorForCurrentSheet();
    }
    
    updateSheetList() {
        const sheetNames = this.workbook.SheetNames;
        
        if (sheetNames.length === 0) {
            this.elements.sheetList.innerHTML = '<li class="empty-state"><p>No sheets</p></li>';
            return;
        }
        
        this.elements.sheetList.innerHTML = sheetNames.map((name, index) => `
            <li class="sheet-item ${index === this.currentSheetIndex ? 'active' : ''}" data-index="${index}">
                <div class="sheet-item-name">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                        <rect x="3" y="3" width="18" height="18" rx="2" ry="2"></rect>
                        <line x1="3" y1="9" x2="21" y2="9"></line>
                        <line x1="9" y1="21" x2="9" y2="9"></line>
                    </svg>
                    <span>${this.escapeHtml(name)}</span>
                </div>
                <div class="sheet-item-actions">
                    ${sheetNames.length > 1 ? `
                        <button class="sheet-action-btn btn-delete-sheet" data-index="${index}" title="Delete sheet">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                                <polyline points="3 6 5 6 21 6"></polyline>
                                <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path>
                            </svg>
                        </button>
                    ` : ''}
                </div>
            </li>
        `).join('');
        
        this.elements.sheetList.querySelectorAll('.sheet-item').forEach(item => {
            item.addEventListener('click', (e) => {
                if (!e.target.closest('.btn-delete-sheet')) {
                    const index = parseInt(item.dataset.index);
                    this.switchToSheet(index);
                }
            });
        });
        
        this.elements.sheetList.querySelectorAll('.btn-delete-sheet').forEach(btn => {
            btn.addEventListener('click', (e) => {
                e.stopPropagation();
                const index = parseInt(btn.dataset.index);
                this.deleteSheet(index);
            });
        });
    }
    
    switchToSheet(index) {
        if (index < 0 || index >= this.workbook.SheetNames.length) return;
        
        this.syncCurrentSheetData();
        
        this.currentSheetIndex = index;
        this.updateSheetList();
        this.renderCurrentSheet();
        this.updateGeneratorForCurrentSheet();
    }
    
    renderCurrentSheet() {
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        this.elements.currentSheetName.textContent = sheetName;
        
        const data = this.sheetData[sheetName] || [];
        
        if (this.hotInstance) {
            this.hotInstance.destroy();
        }
        
        const headers = data.length > 0 ? data[0] : [];
        const rowData = data.length > 1 ? data.slice(1) : [];
        
        this.hotInstance = new Handsontable(this.elements.hotContainer, {
            data: rowData,
            colHeaders: headers,
            rowHeaders: true,
            width: '100%',
            height: 'auto',
            autoWrapRow: true,
            autoWrapCol: true,
            licenseKey: 'non-commercial-and-evaluation',
            contextMenu: true,
            formulas: {
                engine: HyperFormula
            },
            afterChange: (changes, source) => {
                if (source !== 'loadData') {
                    this.syncCurrentSheetData();
                    if (changes) {
                        const headerChanged = changes.some(([row]) => row === 0);
                        if (headerChanged) {
                            this.updateGeneratorForCurrentSheet();
                        }
                    }
                }
            }
        });
    }
    
    syncCurrentSheetData() {
        if (!this.hotInstance || !this.workbook) return;
        
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        const headers = this.hotInstance.getColHeader();
        const rowData = this.hotInstance.getData();
        
        const fullData = [headers, ...rowData];
        this.sheetData[sheetName] = fullData;
        
        const worksheet = XLSX.utils.aoa_to_sheet(fullData);
        this.workbook.Sheets[sheetName] = worksheet;
        this.saveState();
    }
    
    addNewSheet() {
        const name = this.elements.newSheetName.value.trim() || `Sheet${this.workbook.SheetNames.length + 1}`;
        const cols = parseInt(this.elements.newSheetCols.value) || 10;
        const rows = parseInt(this.elements.newSheetRows.value) || 100;
        
        if (this.workbook.SheetNames.includes(name)) {
            this.showToast('A sheet with this name already exists', 'error');
            this.closeModal('addSheetModal');
            return;
        }
        
        const data = DataGenerator.generateEmptySheet(cols, rows);
        this.addSheetToWorkbook(name, data);
        
        this.closeModal('addSheetModal');
        this.updateUI();
        
        const newIndex = this.workbook.SheetNames.indexOf(name);
        this.switchToSheet(newIndex);
        
        this.showToast(`Added new sheet "${name}"`, 'success');
        this.elements.newSheetName.value = '';
    }
    
    deleteCurrentSheet() {
        if (this.workbook.SheetNames.length <= 1) {
            this.showToast('Cannot delete the last sheet', 'error');
            return;
        }
        
        this.deleteSheet(this.currentSheetIndex);
    }
    
    deleteSheet(index) {
        const sheetName = this.workbook.SheetNames[index];
        
        if (confirm(`Are you sure you want to delete sheet "${sheetName}"?`)) {
            // Manually delete sheet since book_delete_sheet is not available in this SheetJS version
            const nameIndex = this.workbook.SheetNames.indexOf(sheetName);
            
            if (nameIndex > -1) {
                this.workbook.SheetNames.splice(nameIndex, 1);
                delete this.workbook.Sheets[sheetName];
            }
            
            delete this.sheetData[sheetName];
            
            if (index <= this.currentSheetIndex && this.currentSheetIndex > 0) {
                this.currentSheetIndex--;
            }
            
            // Reset crosswalk state if crosswalk or source is deleted
            if (this.activeCrosswalk) {
                const wasActiveSource = this.activeCrosswalk.sourceSheet === sheetName;
                const wasActiveCrosswalk = this.activeCrosswalk.crosswalkName === sheetName;
                if (wasActiveSource || wasActiveCrosswalk) {
                    this.activeCrosswalk = null;
                    if (this.pushToSheetsSection) {
                        this.pushToSheetsSection.style.display = 'none';
                    }
                }
            }
            
            this.updateUI();
            this.showToast(`Deleted sheet "${sheetName}"`, 'success');
            this.saveState();
        }
    }
    
    openModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) modal.classList.add('active');
    }
    
    closeModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) modal.classList.remove('active');
    }
    
    selectRandomRows() {
        const count = parseInt(this.elements.randomRowCount.value) || 10;
        const action = this.elements.rowAction.value;
        const newSheetName = this.elements.selectedRowsSheetName.value.trim() || `Selected_${Date.now()}`;
        
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        const data = this.sheetData[sheetName];
        
        if (!data || data.length <= 1) {
            this.showToast('No data to select from', 'error');
            this.closeModal('selectRowsModal');
            return;
        }
        
        const headers = data[0];
        const rows = data.slice(1);
        
        if (rows.length === 0) {
            this.showToast('No data rows available', 'error');
            this.closeModal('selectRowsModal');
            return;
        }
        
        const selectedIndices = new Set();
        while (selectedIndices.size < Math.min(count, rows.length)) {
            selectedIndices.add(Math.floor(Math.random() * rows.length));
        }
        
        const selectedRows = Array.from(selectedIndices).map(i => rows[i]);
        const newData = [headers, ...selectedRows];
        
        this.addSheetToWorkbook(newSheetName, newData);
        
        if (action === 'move') {
            const remainingRows = rows.filter((_, i) => !selectedIndices.has(i));
            const updatedData = [headers, ...remainingRows];
            this.sheetData[sheetName] = updatedData;
            const worksheet = XLSX.utils.aoa_to_sheet(updatedData);
            this.workbook.Sheets[sheetName] = worksheet;
        }
        
        this.closeModal('selectRowsModal');
        this.updateUI();
        
        const newIndex = this.workbook.SheetNames.indexOf(newSheetName);
        this.switchToSheet(newIndex);
        
        this.showToast(`Selected ${selectedRows.length} rows to "${newSheetName}"`, 'success');
        this.saveState();
        this.elements.selectedRowsSheetName.value = '';
    }
    
    updateCrosswalkPanel() {
        const sheetNames = this.workbook.SheetNames;
        
        this.elements.sourceSheetSelect.innerHTML = sheetNames.map(name => 
            `<option value="${this.escapeHtml(name)}">${this.escapeHtml(name)}</option>`
        ).join('');
        
        this.updateColumnMapping();
    }
    
    updateColumnMapping() {
        const sourceSheet = this.elements.sourceSheetSelect.value;
        
        // Only reset active crosswalk if the source sheet actually changed
        if (sourceSheet !== this.lastCrosswalkSourceSheet) {
            this.lastCrosswalkSourceSheet = sourceSheet;
            this.activeCrosswalk = null;
            if (this.pushToSheetsSection) {
                this.pushToSheetsSection.style.display = 'none';
            }
        }
        const sourceData = this.sheetData[sourceSheet] || [];
        const sourceColumns = sourceData.length > 0 ? sourceData[0] : [];
        
        const targetSheetsInfo = [];
        
        this.workbook.SheetNames.forEach(name => {
            if (name === sourceSheet) return;
            const targetData = this.sheetData[name] || [];
            if (targetData.length === 0) return;
            
            const targetHeaders = targetData[0];
            let matchCount = 0;
            
            sourceColumns.forEach(sCol => {
                targetHeaders.forEach(tCol => {
                    if (DataGenerator.headersMatch(sCol, tCol)) {
                        matchCount++;
                    }
                });
            });
            
            if (matchCount > 0) {
                targetSheetsInfo.push({ name, matchCount });
            }
        });
        
        this.elements.sourceColumnList.innerHTML = sourceColumns.map((col, i) => `
            <div class="mapping-item">
                <input type="checkbox" class="source-col-check" id="source-col-${i}" value="${i}" checked>
                <label for="source-col-${i}">${this.escapeHtml(String(col))}</label>
            </div>
        `).join('') || '<p style="color: var(--text-secondary); font-size: 0.875rem;">No columns</p>';
        
        if (targetSheetsInfo.length > 0) {
            const matchDetails = targetSheetsInfo.map(t => `${t.name} (${t.matchCount} matched headers)`).join('; ');
            this.elements.targetSheetInfo.innerHTML = `<strong>${targetSheetsInfo.length} matching sheet(s)</strong><br><small>${this.escapeHtml(matchDetails)}</small>`;
        } else {
            this.elements.targetSheetInfo.innerHTML = '<span style="color: var(--text-secondary);">No matching sheets found via fuzzy header comparison</span>';
        }
    }
    
    createCrosswalkSheet() {
        const sourceSheet = this.elements.sourceSheetSelect.value;
        
        const sourceData = this.sheetData[sourceSheet] || [];
        if (sourceData.length < 2) {
            this.showToast('Source sheet must have data rows', 'error');
            return;
        }
        
        const sourceHeaders = sourceData[0];
        const sourceRows = sourceData.slice(1);
        
        // Find all target sheets and matched headers
        const targetMatches = {};
        const targetSheets = this.workbook.SheetNames.filter(name => 
            name !== sourceSheet
        );
        
        let matchedSheetsCount = 0;
        targetSheets.forEach(targetName => {
            const targetData = this.sheetData[targetName] || [];
            if (targetData.length < 2) return;
            
            const targetHeaders = targetData[0];
            const matches = [];
            
            sourceHeaders.forEach((sHeader, sIdx) => {
                const tIdx = targetHeaders.findIndex(tHeader => 
                    DataGenerator.headersMatch(sHeader, tHeader)
                );
                if (tIdx !== -1) {
                    matches.push({ 
                        sourceHeader: sHeader, 
                        targetHeader: targetHeaders[tIdx],
                        sourceCol: sIdx, 
                        targetCol: tIdx 
                    });
                }
            });
            
            if (matches.length > 0) {
                targetMatches[targetName] = matches;
                matchedSheetsCount++;
            }
        });
        
        if (matchedSheetsCount === 0) {
            this.showToast('No target sheets with matching headers found', 'error');
            return;
        }
        
        // Determine email mode for crosswalk
        const hasEmailHeader = sourceHeaders.some(h => 
            DataGenerator.detectFieldType(h) === 'email'
        );
        const emailMode = hasEmailHeader ? (this.elements.emailMode?.value || 'replace-all') : 'replace-all';
        const emailDomain = this.elements.emailDomain?.value?.trim() || 'example.com';
        
        // Generate pseudo data for source rows and build value mapping
        const allCols = sourceHeaders.map((_, i) => i);
        const pseudoData = DataGenerator.generateFromHeaders(sourceHeaders, sourceRows.length, {
            currentData: sourceData,
            emailDomain,
            emailMode,
            preserveDomain: emailMode === 'preserve-domain',
            selectedCols: allCols
        });
        
        const pseudoRows = pseudoData.slice(1);
        
        // Build original -> pseudo mapping per header
        const mappings = {};
        
        sourceHeaders.forEach((header, colIdx) => {
            const fieldType = DataGenerator.detectFieldType(header);
            const isEmail = fieldType === 'email';
            
            for (let rowIdx = 0; rowIdx < sourceRows.length; rowIdx++) {
                const origVal = sourceRows[rowIdx]?.[colIdx];
                const pseudoVal = pseudoRows[rowIdx]?.[colIdx];
                
                if (origVal === undefined || origVal === null || String(origVal).trim() === '') continue;
                if (pseudoVal === undefined || pseudoVal === null || String(pseudoVal).trim() === '') continue;
                
                // For emails, preserve domain if requested
                let finalPseudo = pseudoVal;
                if (isEmail && emailMode === 'preserve-domain') {
                    const origDomain = String(origVal).split('@')[1];
                    if (origDomain && origDomain.includes('!') === false) {
                        const pseudoLocal = String(pseudoVal).split('@')[0];
                        finalPseudo = `${pseudoLocal}@${origDomain}`;
                    }
                }
                
                const key = `${header}|${String(origVal)}`;
                mappings[key] = finalPseudo;
            }
        });
        
        // Build crosswalk sheet data
        const crosswalkData = [];
        const crosswalkName = `Crosswalk_${Date.now()}`;
        
        // Original data block
        crosswalkData.push([`=== Original Data (${sourceSheet}) ===`]);
        crosswalkData.push(sourceHeaders);
        sourceRows.forEach(row => crosswalkData.push(row));
        
        // Separator
        crosswalkData.push([]);
        
        // Pseudo data block
        crosswalkData.push([`=== Pseudo Data (${pseudoData[0].join(', ')}) ===`]);
        crosswalkData.push(sourceHeaders);
        pseudoRows.forEach(row => crosswalkData.push(row));
        
        // Separator
        crosswalkData.push([]);
        
        // Mapping table
        crosswalkData.push(['=== Value Mappings ===']);
        crosswalkData.push(['Header', 'Original Value', 'Pseudo Value']);
        const mappingRows = [];
        sourceHeaders.forEach((header, colIdx) => {
            for (const [key, pseudoVal] of Object.entries(mappings)) {
                if (key.startsWith(`${header}|`)) {
                    const origVal = key.substring(header.length + 1);
                    mappingRows.push([header, origVal, pseudoVal]);
                }
            }
        });
        mappingRows.sort((a, b) => a[0].localeCompare(b[0]) || String(a[1]).localeCompare(String(b[1])));
        mappingRows.forEach(row => crosswalkData.push(row));
        
        // Save crosswalk sheet
        this.sheetData[crosswalkName] = crosswalkData;
        const crosswalkSheet = XLSX.utils.aoa_to_sheet(crosswalkData);
        XLSX.utils.book_append_sheet(this.workbook, crosswalkSheet, crosswalkName);
        
        // Store active crosswalk state
        this.activeCrosswalk = {
            sourceSheet,
            crosswalkName,
            mappings,
            targetMatches,
            emailMode,
            emailDomain
        };
        
        // Update UI
        this.pushToSheetsSection.style.display = 'block';
        this.showPushSheetList();
        
        const newIndex = this.workbook.SheetNames.indexOf(crosswalkName);
        this.switchToSheet(newIndex);
        
        this.updateUI();
        this.showToast(`Created crosswalk "${crosswalkName}" with ${matchedSheetsCount} matching sheet(s) — use Push to Sheets to apply`, 'success');
        this.saveState();
    }
    
    showPushSheetList() {
        if (!this.activeCrosswalk) {
            this.pushSheetList.innerHTML = '<p class="form-hint">No active crosswalk. Create a crosswalk first.</p>';
            return;
        }
        
        const targetMatches = this.activeCrosswalk.targetMatches;
        const targetNames = Object.keys(targetMatches);
        
        if (targetNames.length === 0) {
            this.pushSheetList.innerHTML = '<p class="form-hint">No target sheets with matching headers</p>';
            return;
        }
        
        this.pushSheetList.innerHTML = targetNames.map(name => {
            const matches = targetMatches[name];
            const headers = matches.map(m => m.targetHeader).join(', ');
            return `
                <div style="margin-bottom: 6px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; font-size: 0.875rem;">
                        <input type="checkbox" class="push-sheet-check" value="${this.escapeHtml(name)}" style="width: auto;">
                        <span style="font-weight: 500;">${this.escapeHtml(name)}</span>
                        <span style="color: var(--text-secondary); font-size: 0.8rem;">(${headers})</span>
                    </label>
                </div>
            `;
        }).join('');
    }
    
    pushCrosswalkToSheets() {
        if (!this.activeCrosswalk) {
            this.showToast('No active crosswalk. Create a crosswalk first.', 'error');
            return;
        }
        
        const selectedChecks = this.pushSheetList.querySelectorAll('.push-sheet-check:checked');
        const selectedSheets = Array.from(selectedChecks).map(cb => cb.value);
        
        if (selectedSheets.length === 0) {
            this.showToast('Select at least one sheet to push to', 'warning');
            return;
        }
        
        const { mappings, targetMatches } = this.activeCrosswalk;
        let totalRowsUpdated = 0;
        
        selectedSheets.forEach(sheetName => {
            const targetData = this.sheetData[sheetName] || [];
            if (targetData.length < 2) return;
            
            const targetHeaders = targetData[0];
            const matches = targetMatches[sheetName] || [];
            
            // Build per-header lookup maps
            const lookupMaps = {};
            matches.forEach(match => {
                const headerMap = new Map();
                for (const [key, pseudoVal] of Object.entries(mappings)) {
                    if (key.startsWith(`${match.sourceHeader}|`)) {
                        const origVal = key.substring(match.sourceHeader.length + 1);
                        headerMap.set(String(origVal), pseudoVal);
                        // Also add case-insensitive variants
                        headerMap.set(String(origVal).toLowerCase(), pseudoVal);
                    }
                }
                lookupMaps[match.targetCol] = headerMap;
            });
            
            // Replace values in target data
            for (let rowIdx = 1; rowIdx < targetData.length; rowIdx++) {
                const row = targetData[rowIdx];
                let rowUpdated = false;
                
                matches.forEach(match => {
                    const cellVal = row[match.targetCol];
                    if (cellVal === undefined || cellVal === null) return;
                    
                    const cellStr = String(cellVal);
                    const colMap = lookupMaps[match.targetCol];
                    const pseudoVal = colMap.get(cellStr) || colMap.get(cellStr.toLowerCase());
                    
                    if (pseudoVal !== undefined) {
                        row[match.targetCol] = pseudoVal;
                        rowUpdated = true;
                    }
                });
                
                if (rowUpdated) totalRowsUpdated++;
            }
            
            this.sheetData[sheetName] = targetData;
            const worksheet = XLSX.utils.aoa_to_sheet(targetData);
            this.workbook.Sheets[sheetName] = worksheet;
        });
        
        this.updateUI();
        this.updateStats();
        this.saveState();
        this.showToast(`Pushed pseudo data to ${selectedSheets.length} sheet(s), updated ${totalRowsUpdated} row(s)`, 'success');
    }
    
    updateStats() {
        const sheetNames = this.workbook.SheetNames;
        
        let totalRows = 0;
        let totalCols = 0;
        
        sheetNames.forEach(name => {
            const data = this.sheetData[name] || [];
            totalRows += Math.max(0, data.length - 1);
            if (data.length > 0) {
                totalCols = Math.max(totalCols, data[0].length);
            }
        });
        
        this.elements.statTotalSheets.textContent = sheetNames.length;
        this.elements.statTotalRows.textContent = totalRows.toLocaleString();
        this.elements.statTotalCols.textContent = totalCols;
    }

    updateGeneratorForCurrentSheet() {
        const container = this.elements.headerMappingList;
        const sourceSelect = this.elements.sourceSheetForGeneration;
        const targetSelect = this.elements.targetSheetForGeneration;
        const manualContainer = this.elements.manualMappingContainer;
        
        if (!this.workbook || this.workbook.SheetNames.length === 0) {
            manualContainer.style.display = 'none';
            this.elements.genModeIndicator.textContent = 'No workbook loaded';
            this.elements.genModeIndicator.className = 'form-hint';
            this.elements.emailModeGroup.style.display = 'none';
            this.elements.emailDomainGroup.style.display = 'none';
            return;
        }
        
        const sourceSheet = sourceSelect.value;
        const targetSheet = targetSelect.value;
        
        if (!sourceSheet) {
            manualContainer.style.display = 'none';
            this.elements.genModeIndicator.textContent = 'Select a source sheet to begin';
            this.elements.genModeIndicator.className = 'form-hint';
            this.elements.emailModeGroup.style.display = 'none';
            this.elements.emailDomainGroup.style.display = 'none';
            return;
        }
        
        manualContainer.style.display = 'block';
        
        const sourceData = this.sheetData[sourceSheet] || [];
        if (sourceData.length === 0 || !sourceData[0]) {
            container.innerHTML = '<p class="form-hint">Source sheet has no headers</p>';
            return;
        }
        
        const headers = sourceData[0];
        const isEmailMode = targetSheet && headers.some(h => {
            const norm = String(h).toLowerCase();
            return norm.includes('email') || norm.includes('mail');
        });
        
        this.elements.emailModeGroup.style.display = isEmailMode ? 'block' : 'none';
        this.elements.emailDomainGroup.style.display = isEmailMode ? 'block' : 'none';
        
        if (isEmailMode) {
            this.elements.genModeIndicator.textContent = `Header Mapping: ${headers.length} header(s) — Email mode active`;
            this.elements.genModeIndicator.className = 'form-hint detected';
        } else {
            this.elements.genModeIndicator.textContent = `Header Mapping: ${headers.length} header(s)`;
            this.elements.genModeIndicator.className = 'form-hint';
        }
        
        let html = '';
        headers.forEach((header, colIdx) => {
            const isEmail = String(header).toLowerCase().includes('email') || String(header).toLowerCase().includes('mail');
            const fieldType = DataGenerator.detectFieldType(header);
            html += `
                <div class="mapping-item" style="margin-bottom: 8px; padding: 6px; border: 1px solid var(--border-color); border-radius: 6px;">
                    <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 4px;">
                        <input type="checkbox" class="gen-field-check" data-col-index="${colIdx}" data-field-type="${fieldType}" ${isEmail ? 'checked' : ''} style="width: auto;">
                        <span style="font-weight: 500;">${this.escapeHtml(String(header))}</span>
                        ${isEmail ? '<span class="field-type-badge">Email</span>' : ''}
                    </div>
                    <input type="text" class="form-input" style="font-size: 0.85rem; padding: 4px 8px;" 
                           data-mapping-input="${colIdx}" 
                           placeholder="Maps to header in target sheet (default: same name)" 
                           value="${this.escapeHtml(String(header))}">
                </div>
            `;
        });
        
        container.innerHTML = html;
        
        // Auto-enable first/last name when email is checked
        container.querySelectorAll('.gen-field-check').forEach(cb => {
            cb.addEventListener('change', () => {
                if (cb.dataset.fieldType === 'email' && cb.checked) {
                    const targetSheet = targetSelect.value;
                    if (!targetSheet) {
                        this.showToast('Select a target sheet first', 'warning');
                        cb.checked = false;
                        return;
                    }
                    const targetData = this.sheetData[targetSheet] || [];
                    const targetHeaders = targetData.length > 0 ? targetData[0] : [];
                    const hasFirst = targetHeaders.some(h => String(h).toLowerCase().includes('first') || String(h).toLowerCase().includes('fname'));
                    const hasLast = targetHeaders.some(h => String(h).toLowerCase().includes('last') || String(h).toLowerCase().includes('lname'));
                    
                    if (!hasFirst) {
                        const firstInput = container.querySelector('[data-mapping-input]');
                        if (firstInput) firstInput.value += ', First Name';
                    }
                    if (!hasLast) {
                        const lastInput = container.querySelector('[data-mapping-input]');
                        if (lastInput) lastInput.value += ', Last Name';
                    }
                    
                    const firstCb = container.querySelector('.gen-field-check[data-field-type="firstName"]');
                    const lastCb = container.querySelector('.gen-field-check[data-field-type="lastName"]');
                    if (firstCb && !firstCb.checked) firstCb.checked = true;
                    if (lastCb && !lastCb.checked) lastCb.checked = true;
                }
            });
        });
    }

    populateGenerationSheets() {
        if (!this.workbook) return;
        
        const currentCount = this.workbook.SheetNames.length;
        if (currentCount === this.lastPopulatedSheetCount) return;
        
        const sourceSelect = this.elements.sourceSheetForGeneration;
        const targetSelect = this.elements.targetSheetForGeneration;
        
        const currentSource = sourceSelect.value;
        const currentTarget = targetSelect.value;
        
        const optionsHtml = this.workbook.SheetNames.map(name => 
            `<option value="${this.escapeHtml(name)}">${this.escapeHtml(name)}</option>`
        ).join('');
        
        sourceSelect.innerHTML = optionsHtml;
        sourceSelect.value = currentSource && this.workbook.SheetNames.includes(currentSource) ? currentSource : (this.workbook.SheetNames[0] || '');
        
        targetSelect.innerHTML = optionsHtml;
        targetSelect.value = currentTarget && this.workbook.SheetNames.includes(currentTarget) ? currentTarget : (this.workbook.SheetNames[0] || '');
        
        this.lastPopulatedSheetCount = currentCount;
    }

    updateEmailOptionVisibility() {
        const container = this.elements.headerMappingList;
        const emailChecked = !!container.querySelector('.gen-field-check[data-field-type="email"]:checked');
        this.elements.emailModeGroup.style.display = emailChecked ? 'block' : 'none';
        this.elements.emailDomainGroup.style.display = emailChecked ? 'block' : 'none';
    }
    
    showToast(message, type = 'info') {
        const toast = document.createElement('div');
        toast.className = `toast ${type}`;
        
        const icons = {
            success: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="20 6 9 17 4 12"></polyline></svg>',
            error: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="12"></line><line x1="12" y1="16" x2="12.01" y2="16"></line></svg>',
            warning: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"></path><line x1="12" y1="9" x2="12" y2="13"></line><line x1="12" y1="17" x2="12.01" y2="17"></line></svg>',
            info: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="16" x2="12" y2="12"></line><line x1="12" y1="8" x2="12.01" y2="8"></line></svg>'
        };
        
        toast.innerHTML = `
            <div class="toast-icon">${icons[type] || icons.info}</div>
            <div class="toast-message">${this.escapeHtml(message)}</div>
        `;
        
        this.elements.toastContainer.appendChild(toast);
        
        setTimeout(() => {
            toast.style.animation = 'slideIn 0.3s reverse';
            setTimeout(() => toast.remove(), 300);
        }, 4000);
    }
    
    escapeHtml(text) {
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }
}

document.addEventListener('DOMContentLoaded', () => {
    window.app = new ExcelWorkbookManager();
});