/**
 * Excel Workbook Manager - Main Application
 * Handles workbook creation, import/export, sheet management, and crosswalk functionality
 */

class ExcelWorkbookManager {
    constructor() {
        // State
        this.workbook = null;
        this.currentSheetIndex = 0;
        this.hotInstance = null;
        this.sheetData = {}; // Store raw data for each sheet
        
        // DOM Elements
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
            
            // Generate form
            genSheetName: document.getElementById('genSheetName'),
            genRowCount: document.getElementById('genRowCount'),
            genFirstName: document.getElementById('genFirstName'),
            genLastName: document.getElementById('genLastName'),
            genEmail: document.getElementById('genEmail'),
            emailDomain: document.getElementById('emailDomain'),
            genInstitution: document.getElementById('genInstitution'),
            genDates: document.getElementById('genDates'),
            genBoolean: document.getElementById('genBoolean'),
            genPhone: document.getElementById('genPhone'),
            genAddress: document.getElementById('genAddress'),
            
            // Crosswalk
            sourceSheetSelect: document.getElementById('sourceSheetSelect'),
            targetSheetSelect: document.getElementById('targetSheetSelect'),
            sourceColumnList: document.getElementById('sourceColumnList'),
            targetColumnList: document.getElementById('targetColumnList'),
            formulaType: document.getElementById('formulaType'),
            statTotalSheets: document.getElementById('statTotalSheets'),
            statTotalRows: document.getElementById('statTotalRows'),
            statTotalCols: document.getElementById('statTotalCols'),
            
            // Add Sheet Modal
            addSheetModal: document.getElementById('addSheetModal'),
            newSheetName: document.getElementById('newSheetName'),
            newSheetCols: document.getElementById('newSheetCols'),
            newSheetRows: document.getElementById('newSheetRows'),
            btnConfirmAddSheet: document.getElementById('btnConfirmAddSheet'),
            
            // Select Rows Modal
            selectRowsModal: document.getElementById('selectRowsModal'),
            randomRowCount: document.getElementById('randomRowCount'),
            rowAction: document.getElementById('rowAction'),
            selectedRowsSheetName: document.getElementById('selectedRowsSheetName'),
            btnConfirmSelectRows: document.getElementById('btnConfirmSelectRows')
        };
        
        this.init();
    }
    
    init() {
        this.bindEvents();
        this.loadInitialState();
    }
    
    bindEvents() {
        // Header buttons
        this.elements.btnNewWorkbook.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnNewFromEmpty.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnImport.addEventListener('click', () => this.elements.fileInput.click());
        this.elements.btnExport.addEventListener('click', () => this.exportWorkbook());
        this.elements.fileInput.addEventListener('change', (e) => this.handleFileImport(e));
        
        // Generate button
        this.elements.btnGenerate.addEventListener('click', () => this.generateSheet());
        
        // Sheet management
        this.elements.btnAddSheet.addEventListener('click', () => this.openModal('addSheetModal'));
        this.elements.btnDeleteSheet.addEventListener('click', () => this.deleteCurrentSheet());
        this.elements.btnSelectRows.addEventListener('click', () => this.openModal('selectRowsModal'));
        
        // Crosswalk
        this.elements.btnCreateCrosswalk.addEventListener('click', () => this.createCrosswalkSheet());
        this.elements.sourceSheetSelect.addEventListener('change', () => this.updateColumnMapping());
        this.elements.targetSheetSelect.addEventListener('change', () => this.updateColumnMapping());
        
        // Modal confirmations
        this.elements.btnConfirmAddSheet.addEventListener('click', () => this.addNewSheet());
        this.elements.btnConfirmSelectRows.addEventListener('click', () => this.selectRandomRows());
        
        // Modal close handlers
        document.querySelectorAll('[data-modal]').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const modalId = e.target.dataset.modal;
                if (modalId) this.closeModal(modalId);
            });
        });
        
        // Close modal on overlay click
        document.querySelectorAll('.modal-overlay').forEach(overlay => {
            overlay.addEventListener('click', (e) => {
                if (e.target === overlay) {
                    this.closeModal(overlay.id);
                }
            });
        });
        
        // Keyboard shortcuts
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape') {
                document.querySelectorAll('.modal-overlay.active').forEach(modal => {
                    this.closeModal(modal.id);
                });
            }
            // Ctrl+S to export
            if (e.ctrlKey && e.key === 's' && this.workbook) {
                e.preventDefault();
                this.exportWorkbook();
            }
        });
    }
    
    loadInitialState() {
        // Check if there's saved state in localStorage
        const savedState = localStorage.getItem('excelWorkbookState');
        if (savedState) {
            try {
                const state = JSON.parse(savedState);
                // Could restore state here if needed
            } catch (e) {
                console.log('No valid saved state found');
            }
        }
    }
    
    createNewWorkbook() {
        this.workbook = XLSX.utils.book_new();
        this.sheetData = {};
        this.currentSheetIndex = 0;
        
        // Add initial empty sheet
        const initialData = DataGenerator.generateEmptySheet(10, 100);
        this.addSheetToWorkbook('Sheet1', initialData);
        
        this.updateUI();
        this.showToast('New workbook created successfully', 'success');
    }
    
    handleFileImport(event) {
        const file = event.target.files[0];
        if (!file) return;
        
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                this.workbook = XLSX.read(data, { type: 'array', cellStyles: true });
                
                // Load all sheet data
                this.sheetData = {};
                this.workbook.SheetNames.forEach((sheetName, index) => {
                    const worksheet = this.workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    this.sheetData[sheetName] = jsonData;
                });
                
                this.currentSheetIndex = 0;
                this.updateUI();
                this.showToast(`Imported "${file.name}" successfully`, 'success');
                
                // Reset file input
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
            // Update workbook with current data from Handsontable
            this.syncCurrentSheetData();
            
            // Generate Excel file
            const wbout = XLSX.write(this.workbook, { bookType: 'xlsx', type: 'array' });
            const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            
            // Download using FileSaver
            saveAs(blob, this.workbook.Properties?.Title || 'workbook.xlsx');
            
            this.showToast('Workbook exported successfully', 'success');
        } catch (error) {
            console.error('Export error:', error);
            this.showToast('Error exporting workbook', 'error');
        }
    }
    
    generateSheet() {
        const sheetName = this.elements.genSheetName.value.trim() || `Sheet${Object.keys(this.sheetData).length + 1}`;
        const rowCount = parseInt(this.elements.genRowCount.value) || 100;
        
        const options = {
            firstName: this.elements.genFirstName.checked,
            lastName: this.elements.genLastName.checked,
            email: this.elements.genEmail.checked,
            emailDomain: this.elements.emailDomain.value.trim() || 'example.com',
            institution: this.elements.genInstitution.checked,
            dates: this.elements.genDates.checked,
            boolean: this.elements.genBoolean.checked,
            phone: this.elements.genPhone.checked,
            address: this.elements.genAddress.checked
        };
        
        const data = DataGenerator.generateData(rowCount, options);
        
        if (this.workbook) {
            this.addSheetToWorkbook(sheetName, data);
            this.updateUI();
            this.showToast(`Generated sheet "${sheetName}" with ${rowCount} rows`, 'success');
        } else {
            // Create new workbook with generated data
            this.createNewWorkbook();
            // Replace the default sheet
            XLSX.utils.book_delete_sheet(this.workbook, 'Sheet1');
            this.addSheetToWorkbook(sheetName, data);
            delete this.sheetData['Sheet1'];
            this.updateUI();
            this.showToast(`Created new workbook with generated sheet "${sheetName}"`, 'success');
        }
    }
    
    addSheetToWorkbook(name, data) {
        const worksheet = XLSX.utils.aoa_to_sheet(data);
        XLSX.utils.book_append_sheet(this.workbook, worksheet, name);
        this.sheetData[name] = data;
    }
    
    updateUI() {
        if (!this.workbook || this.workbook.SheetNames.length === 0) {
            this.elements.spreadsheetContainer.style.display = 'none';
            this.elements.emptyState.style.display = 'block';
            this.elements.crosswalkPanel.classList.remove('active');
            this.elements.btnExport.disabled = true;
            this.elements.btnAddSheet.disabled = true;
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
        
        // Add click handlers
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
        
        // Sync current sheet data before switching
        this.syncCurrentSheetData();
        
        this.currentSheetIndex = index;
        this.updateSheetList();
        this.renderCurrentSheet();
    }
    
    renderCurrentSheet() {
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        this.elements.currentSheetName.textContent = sheetName;
        
        const data = this.sheetData[sheetName] || [];
        
        // Destroy existing instance
        if (this.hotInstance) {
            this.hotInstance.destroy();
        }
        
        // Create Handsontable instance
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
            conditionalFormatting: {
                highlightStyle: {
                    backgroundColor: '#ffe6e6'
                }
            },
            cells: function(row, col) {
                const cellProperties = {};
                // Add basic validation and formatting
                return cellProperties;
            },
            afterChange: (changes, source) => {
                if (source !== 'loadData') {
                    this.syncCurrentSheetData();
                }
            }
        });
    }
    
    syncCurrentSheetData() {
        if (!this.hotInstance || !this.workbook) return;
        
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        const headers = this.hotInstance.getColHeader();
        const rowData = this.hotInstance.getData();
        
        // Combine headers and data
        const fullData = [headers, ...rowData];
        this.sheetData[sheetName] = fullData;
        
        // Update workbook
        const worksheet = XLSX.utils.aoa_to_sheet(fullData);
        this.workbook.Sheets[sheetName] = worksheet;
    }
    
    addNewSheet() {
        const name = this.elements.newSheetName.value.trim() || `Sheet${this.workbook.SheetNames.length + 1}`;
        const cols = parseInt(this.elements.newSheetCols.value) || 10;
        const rows = parseInt(this.elements.newSheetRows.value) || 100;
        
        // Check if sheet name already exists
        if (this.workbook.SheetNames.includes(name)) {
            this.showToast('A sheet with this name already exists', 'error');
            this.closeModal('addSheetModal');
            return;
        }
        
        const data = DataGenerator.generateEmptySheet(cols, rows);
        this.addSheetToWorkbook(name, data);
        
        this.closeModal('addSheetModal');
        this.updateUI();
        
        // Switch to new sheet
        const newIndex = this.workbook.SheetNames.indexOf(name);
        this.switchToSheet(newIndex);
        
        this.showToast(`Added new sheet "${name}"`, 'success');
        
        // Reset form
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
            XLSX.utils.book_delete_sheet(this.workbook, sheetName);
            delete this.sheetData[sheetName];
            
            // Adjust current index
            if (index <= this.currentSheetIndex && this.currentSheetIndex > 0) {
                this.currentSheetIndex--;
            }
            
            this.updateUI();
            this.showToast(`Deleted sheet "${sheetName}"`, 'success');
        }
    }
    
    openModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.add('active');
        }
    }
    
    closeModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.remove('active');
        }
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
        
        // Select random rows
        const selectedIndices = new Set();
        while (selectedIndices.size < Math.min(count, rows.length)) {
            selectedIndices.add(Math.floor(Math.random() * rows.length));
        }
        
        const selectedRows = Array.from(selectedIndices).map(i => rows[i]);
        const newData = [headers, ...selectedRows];
        
        // Add as new sheet
        this.addSheetToWorkbook(newSheetName, newData);
        
        if (action === 'move') {
            // Remove selected rows from current sheet
            const remainingRows = rows.filter((_, i) => !selectedIndices.has(i));
            const updatedData = [headers, ...remainingRows];
            this.sheetData[sheetName] = updatedData;
            const worksheet = XLSX.utils.aoa_to_sheet(updatedData);
            this.workbook.Sheets[sheetName] = worksheet;
        }
        
        this.closeModal('selectRowsModal');
        this.updateUI();
        
        // Switch to new sheet
        const newIndex = this.workbook.SheetNames.indexOf(newSheetName);
        this.switchToSheet(newIndex);
        
        this.showToast(`Selected ${selectedRows.length} rows to "${newSheetName}"`, 'success');
        
        // Reset form
        this.elements.selectedRowsSheetName.value = '';
    }
    
    updateCrosswalkPanel() {
        const sheetNames = this.workbook.SheetNames;
        
        // Update selects
        this.elements.sourceSheetSelect.innerHTML = sheetNames.map(name => 
            `<option value="${this.escapeHtml(name)}">${this.escapeHtml(name)}</option>`
        ).join('');
        
        this.elements.targetSheetSelect.innerHTML = sheetNames.map(name => 
            `<option value="${this.escapeHtml(name)}">${this.escapeHtml(name)}</option>`
        ).join('');
        
        this.updateColumnMapping();
    }
    
    updateColumnMapping() {
        const sourceSheet = this.elements.sourceSheetSelect.value;
        const targetSheet = this.elements.targetSheetSelect.value;
        
        const sourceData = this.sheetData[sourceSheet] || [];
        const targetData = this.sheetData[targetSheet] || [];
        
        const sourceColumns = sourceData.length > 0 ? sourceData[0] : [];
        const targetColumns = targetData.length > 0 ? targetData[0] : [];
        
        // Render source columns
        this.elements.sourceColumnList.innerHTML = sourceColumns.map((col, i) => `
            <div class="mapping-item">
                <input type="checkbox" id="source-col-${i}" value="${i}" checked>
                <label for="source-col-${i}">${this.escapeHtml(String(col))}</label>
            </div>
        `).join('') || '<p style="color: var(--text-secondary); font-size: 0.875rem;">No columns</p>';
        
        // Render target columns
        this.elements.targetColumnList.innerHTML = targetColumns.map((col, i) => `
            <div class="mapping-item">
                <select class="target-col-map" data-target-col="${i}">
                    <option value="">-- No Mapping --</option>
                    ${sourceColumns.map((sCol, j) => `
                        <option value="${j}">${this.escapeHtml(String(sCol))}</option>
                    `).join('')}
                </select>
            </div>
        `).join('') || '<p style="color: var(--text-secondary); font-size: 0.875rem;">No columns</p>';
    }
    
    createCrosswalkSheet() {
        const sourceSheet = this.elements.sourceSheetSelect.value;
        const targetSheet = this.elements.targetSheetSelect.value;
        const formulaType = this.elements.formulaType.value;
        
        const sourceData = this.sheetData[sourceSheet] || [];
        const targetData = this.sheetData[targetSheet] || [];
        
        if (sourceData.length < 2 || targetData.length < 2) {
            this.showToast('Both sheets must have data rows', 'error');
            return;
        }
        
        const sourceHeaders = sourceData[0];
        const targetHeaders = targetData[0];
        
        // Get column mappings
        const mappings = [];
        const targetSelects = this.elements.targetColumnList.querySelectorAll('.target-col-map');
        
        targetSelects.forEach(select => {
            const targetColIndex = parseInt(select.dataset.targetCol);
            const sourceColIndex = select.value;
            
            if (sourceColIndex !== '') {
                mappings.push({
                    targetCol: targetColIndex,
                    targetHeader: targetHeaders[targetColIndex],
                    sourceCol: parseInt(sourceColIndex),
                    sourceHeader: sourceHeaders[parseInt(sourceColIndex)]
                });
            }
        });
        
        if (mappings.length === 0) {
            this.showToast('Please map at least one column pair', 'error');
            return;
        }
        
        // Create crosswalk sheet
        const crosswalkName = `Crosswalk_${Date.now()}`;
        const crosswalkData = [];
        
        // Header row
        const headerRow = [...targetHeaders, ...mappings.map(m => `${m.sourceHeader} (from ${sourceSheet})`)];
        crosswalkData.push(headerRow);
        
        // Data rows with formulas
        for (let i = 1; i < targetData.length; i++) {
            const targetRow = [...targetData[i]];
            
            mappings.forEach((mapping, idx) => {
                const lookupValue = targetData[i][0]; // Assuming first column is the key
                const formula = this.generateFormula(formulaType, mapping, sourceSheet, i + 2);
                targetRow.push(formula);
            });
            
            crosswalkData.push(targetRow);
        }
        
        this.addSheetToWorkbook(crosswalkName, crosswalkData);
        this.updateUI();
        
        // Switch to crosswalk sheet
        const newIndex = this.workbook.SheetNames.indexOf(crosswalkName);
        this.switchToSheet(newIndex);
        
        this.showToast(`Created crosswalk sheet "${crosswalkName}"`, 'success');
    }
    
    generateFormula(formulaType, mapping, sourceSheet, rowNum) {
        const sourceColLetter = this.columnIndexToLetter(mapping.sourceCol + 1);
        const lookupColLetter = 'A'; // Assuming first column is key
        
        switch (formulaType) {
            case 'VLOOKUP':
                return `=VLOOKUP($A${rowNum},'${sourceSheet}'!$A:$${sourceColLetter},${mapping.sourceCol + 1},FALSE)`;
            
            case 'XLOOKUP':
                return `=XLOOKUP($A${rowNum},'${sourceSheet}'!$A:$A,'${sourceSheet}'!$${sourceColLetter}:$${sourceColLetter})`;
            
            case 'INDEX_MATCH':
                return `=INDEX('${sourceSheet}'!$${sourceColLetter}:$${sourceColLetter},MATCH($A${rowNum},'${sourceSheet}'!$A:$A,0))`;
            
            default:
                return `=VLOOKUP($A${rowNum},'${sourceSheet}'!$A:$${sourceColLetter},${mapping.sourceCol + 1},FALSE)`;
        }
    }
    
    columnIndexToLetter(col) {
        let letter = '';
        while (col > 0) {
            col--;
            letter = String.fromCharCode(65 + (col % 26)) + letter;
            col = Math.floor(col / 26);
        }
        return letter;
    }
    
    updateStats() {
        const sheetNames = this.workbook.SheetNames;
        
        let totalRows = 0;
        let totalCols = 0;
        
        sheetNames.forEach(name => {
            const data = this.sheetData[name] || [];
            totalRows += Math.max(0, data.length - 1); // Exclude header
            if (data.length > 0) {
                totalCols = Math.max(totalCols, data[0].length);
            }
        });
        
        this.elements.statTotalSheets.textContent = sheetNames.length;
        this.elements.statTotalRows.textContent = totalRows.toLocaleString();
        this.elements.statTotalCols.textContent = totalCols;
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
        
        // Auto-remove after 4 seconds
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

// Initialize app when DOM is ready
document.addEventListener('DOMContentLoaded', () => {
    window.app = new ExcelWorkbookManager();
});
