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
        this.sheetData = {};
        this.selectedRows = null;
        
        // DOM Elements
        this.elements = {};
        
        this.init();
    }
    
    init() {
        this.cacheElements();
        this.bindEvents();
        this.initGSAPAnimations();
    }
    
    cacheElements() {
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
    }
    
    bindEvents() {
        // Header buttons
        this.elements.btnNewWorkbook?.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnNewFromEmpty?.addEventListener('click', () => this.createNewWorkbook());
        this.elements.btnImport?.addEventListener('click', () => this.elements.fileInput.click());
        this.elements.btnExport?.addEventListener('click', () => this.exportWorkbook());
        this.elements.fileInput?.addEventListener('change', (e) => this.handleFileImport(e));
        
        // Generate button
        this.elements.btnGenerate?.addEventListener('click', () => this.generateSheet());
        
        // Sheet management
        this.elements.btnAddSheet?.addEventListener('click', () => this.openModal('addSheetModal'));
        this.elements.btnDeleteSheet?.addEventListener('click', () => this.deleteCurrentSheet());
        this.elements.btnSelectRows?.addEventListener('click', () => this.openSelectRowsModal());
        
        // Crosswalk
        this.elements.btnCreateCrosswalk?.addEventListener('click', () => this.createCrosswalkSheet());
        this.elements.sourceSheetSelect?.addEventListener('change', () => this.updateColumnMapping());
        this.elements.targetSheetSelect?.addEventListener('change', () => this.updateColumnMapping());
        
        // Modal confirmations
        this.elements.btnConfirmAddSheet?.addEventListener('click', () => this.addNewSheet());
        this.elements.btnConfirmSelectRows?.addEventListener('click', () => this.selectRandomRows());
        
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
            if (e.ctrlKey && e.key === 's' && this.workbook) {
                e.preventDefault();
                this.exportWorkbook();
            }
        });
    }
    
    initGSAPAnimations() {
        // Animate elements on load
        gsap.to('.gs-reveal', {
            opacity: 1,
            y: 0,
            duration: 0.6,
            stagger: 0.1,
            ease: 'power2.out'
        });
    }
    
    createNewWorkbook() {
        this.workbook = XLSX.utils.book_new();
        this.sheetData = {};
        this.currentSheetIndex = 0;
        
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
                
                this.sheetData = {};
                this.workbook.SheetNames.forEach((sheetName) => {
                    const worksheet = this.workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    this.sheetData[sheetName] = jsonData;
                });
                
                this.currentSheetIndex = 0;
                this.updateUI();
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
        const sheetName = this.elements.genSheetName.value.trim() || `Sheet${Object.keys(this.sheetData).length + 1}`;
        const rowCount = parseInt(this.elements.genRowCount.value) || 100;
        
        // Get email mode from radio buttons
        const emailModeRadio = document.querySelector('input[name="emailMode"]:checked');
        const emailMode = emailModeRadio ? emailModeRadio.value : 'full';
        
        const options = {
            firstName: this.elements.genFirstName.checked,
            lastName: this.elements.genLastName.checked,
            email: this.elements.genEmail.checked,
            emailDomain: this.elements.emailDomain.value.trim() || 'example.com',
            emailMode: emailMode,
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
            this.createNewWorkbook();
            // Remove default Sheet1 by filtering it out
            this.workbook.SheetNames = this.workbook.SheetNames.filter(name => name !== 'Sheet1');
            delete this.workbook.Sheets['Sheet1'];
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
        
        // Re-trigger GSAP animations for updated content
        gsap.from('.stat-card', {
            scale: 0.8,
            opacity: 0,
            duration: 0.4,
            stagger: 0.1,
            ease: 'back.out(1.7)'
        });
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
            cells: function (row, col) {
                const cellProperties = {};
                if (typeof this.instance.getDataAtCell(row, col) === 'boolean') {
                    cellProperties.type = 'checkbox';
                }
                return cellProperties;
            },
            afterChange: (changes) => {
                if (changes) {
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
        
        const fullData = [headers, ...rowData];
        this.sheetData[sheetName] = fullData;
        
        const worksheet = XLSX.utils.aoa_to_sheet(fullData);
        // Update the workbook sheets object and SheetNames array directly
        this.workbook.Sheets[sheetName] = worksheet;
    }
    
    updateCrosswalkPanel() {
        const sheetNames = this.workbook.SheetNames;
        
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
        
        const sourceHeaders = sourceData.length > 0 ? sourceData[0] : [];
        const targetHeaders = targetData.length > 0 ? targetData[0] : [];
        
        this.elements.sourceColumnList.innerHTML = sourceHeaders.map((header, idx) => `
            <div class="mapping-item">
                <span style="font-size: 0.75rem; color: var(--text-secondary);">${idx + 1}.</span>
                <span style="flex: 1; font-weight: 500;">${this.escapeHtml(String(header))}</span>
            </div>
        `).join('') || '<p class="empty-state">No columns</p>';
        
        this.elements.targetColumnList.innerHTML = targetHeaders.map((header, idx) => `
            <div class="mapping-item">
                <span style="font-size: 0.75rem; color: var(--text-secondary);">${idx + 1}.</span>
                <span style="flex: 1; font-weight: 500;">${this.escapeHtml(String(header))}</span>
            </div>
        `).join('') || '<p class="empty-state">No columns</p>';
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
        
        const crosswalkData = [['Source Sheet', 'Target Sheet', 'Lookup Column', 'Result Column', 'Formula']];
        
        const keyCol = sourceHeaders.findIndex(h => String(h).toLowerCase().includes('email') || String(h).toLowerCase().includes('name'));
        const resultCol = targetHeaders.findIndex(h => !String(h).toLowerCase().includes('email') && !String(h).toLowerCase().includes('name'));
        
        for (let i = 0; i < Math.min(sourceHeaders.length, targetHeaders.length); i++) {
            const sourceCol = String.fromCharCode(65 + i);
            const targetCol = String.fromCharCode(65 + i);
            const rowNum = i + 2;
            
            let formula;
            if (formulaType === 'VLOOKUP') {
                formula = `=VLOOKUP($A${rowNum}, '${targetSheet}'!$A:$Z, ${i + 1}, FALSE)`;
            } else if (formulaType === 'XLOOKUP') {
                formula = `=XLOOKUP($A${rowNum}, '${targetSheet}'!$A:$A, '${targetSheet}'!${targetCol}:${targetCol})`;
            } else {
                formula = `=INDEX('${targetSheet}'!${targetCol}:${targetCol}, MATCH($A${rowNum}, '${targetSheet}'!$A:$A, 0))`;
            }
            
            crosswalkData.push([
                sourceSheet,
                targetSheet,
                sourceHeaders[i],
                targetHeaders[i],
                formula
            ]);
        }
        
        const crosswalkSheetName = `Crosswalk_${sourceSheet}_${targetSheet}`.substring(0, 31);
        this.addSheetToWorkbook(crosswalkSheetName, crosswalkData);
        
        this.updateUI();
        this.switchToSheet(this.workbook.SheetNames.indexOf(crosswalkSheetName));
        this.showToast(`Crosswalk sheet "${crosswalkSheetName}" created`, 'success');
    }
    
    openSelectRowsModal() {
        if (!this.workbook || !this.hotInstance) {
            this.showToast('No active sheet to select rows from', 'error');
            return;
        }
        
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        this.elements.selectedRowsSheetName.value = `${sheetName}_Selected`;
        this.openModal('selectRowsModal');
    }
    
    selectRandomRows() {
        const count = parseInt(this.elements.randomRowCount.value) || 10;
        const action = this.elements.rowAction.value;
        const newSheetName = this.elements.selectedRowsSheetName.value.trim() || 'Selected_Rows';
        
        const currentData = this.sheetData[this.workbook.SheetNames[this.currentSheetIndex]] || [];
        
        if (currentData.length < 2) {
            this.showToast('Not enough data rows to select from', 'error');
            return;
        }
        
        const headers = currentData[0];
        const dataRows = currentData.slice(1);
        
        // Find email column index for deduplication
        const emailIndex = headers.findIndex(h => h && h.toString().toLowerCase().includes('email'));
        
        // Deduplicate rows based on email or first column
        const uniqueMap = new Map();
        dataRows.forEach(row => {
            const key = emailIndex !== -1 ? row[emailIndex] : row[0];
            if (key && !uniqueMap.has(key)) {
                uniqueMap.set(key, row);
            }
        });
        
        const uniqueRows = Array.from(uniqueMap.values());
        
        // Shuffle unique rows and select
        const shuffled = [...uniqueRows].sort(() => Math.random() - 0.5);
        const selected = shuffled.slice(0, Math.min(count, uniqueRows.length));
        
        const newData = [headers, ...selected];
        
        if (action === 'move') {
            const remaining = uniqueRows.filter(row => !selected.includes(row));
            this.sheetData[this.workbook.SheetNames[this.currentSheetIndex]] = [headers, ...remaining];
            this.renderCurrentSheet();
        }
        
        // Remove existing sheet with same name if it exists
        if (this.workbook.SheetNames.includes(newSheetName)) {
            this.workbook.SheetNames = this.workbook.SheetNames.filter(name => name !== newSheetName);
            delete this.workbook.Sheets[newSheetName];
            delete this.sheetData[newSheetName];
        }
        
        this.addSheetToWorkbook(newSheetName, newData);
        this.updateUI();
        this.closeModal('selectRowsModal');
        this.showToast(`Selected ${selected.length} unique rows to "${newSheetName}"`, 'success');
    }
    
    deleteCurrentSheet() {
        if (!this.workbook || this.workbook.SheetNames.length <= 1) {
            this.showToast('Cannot delete the last sheet', 'error');
            return;
        }
        
        const sheetName = this.workbook.SheetNames[this.currentSheetIndex];
        // Manually remove sheet from workbook structure
        this.workbook.SheetNames = this.workbook.SheetNames.filter(name => name !== sheetName);
        delete this.workbook.Sheets[sheetName];
        delete this.sheetData[sheetName];
        
        this.currentSheetIndex = Math.max(0, this.currentSheetIndex - 1);
        this.updateUI();
        this.showToast(`Deleted sheet "${sheetName}"`, 'success');
    }
    
    deleteSheet(index) {
        if (!this.workbook || this.workbook.SheetNames.length <= 1) {
            this.showToast('Cannot delete the last sheet', 'error');
            return;
        }
        
        const sheetName = this.workbook.SheetNames[index];
        // Manually remove sheet from workbook structure
        this.workbook.SheetNames = this.workbook.SheetNames.filter(name => name !== sheetName);
        delete this.workbook.Sheets[sheetName];
        delete this.sheetData[sheetName];
        
        if (index === this.currentSheetIndex) {
            this.currentSheetIndex = Math.max(0, this.currentSheetIndex - 1);
        } else if (index < this.currentSheetIndex) {
            this.currentSheetIndex--;
        }
        
        this.updateUI();
        this.showToast(`Deleted sheet "${sheetName}"`, 'success');
    }
    
    addNewSheet() {
        const name = this.elements.newSheetName.value.trim() || `Sheet${this.workbook.SheetNames.length + 1}`;
        const cols = parseInt(this.elements.newSheetCols.value) || 10;
        const rows = parseInt(this.elements.newSheetRows.value) || 100;
        
        const data = DataGenerator.generateEmptySheet(cols, rows);
        this.addSheetToWorkbook(name, data);
        
        this.closeModal('addSheetModal');
        this.updateUI();
        this.showToast(`Created sheet "${name}"`, 'success');
        
        // Reset form
        this.elements.newSheetName.value = '';
    }
    
    openModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.add('active');
            gsap.from('.modal', {
                scale: 0.9,
                opacity: 0,
                duration: 0.3,
                ease: 'back.out(1.7)'
            });
        }
    }
    
    closeModal(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.remove('active');
        }
    }
    
    updateStats() {
        if (!this.workbook) return;
        
        const totalSheets = this.workbook.SheetNames.length;
        let totalRows = 0;
        let totalCols = 0;
        
        Object.values(this.sheetData).forEach(data => {
            if (data.length > 0) {
                totalRows += data.length - 1;
                totalCols = Math.max(totalCols, data[0]?.length || 0);
            }
        });
        
        gsap.to(this.elements.statTotalSheets, {
            innerText: totalSheets,
            duration: 0.5,
            snap: { innerText: 1 }
        });
        gsap.to(this.elements.statTotalRows, {
            innerText: totalRows,
            duration: 0.5,
            snap: { innerText: 1 }
        });
        gsap.to(this.elements.statTotalCols, {
            innerText: totalCols,
            duration: 0.5,
            snap: { innerText: 1 }
        });
    }
    
    showToast(message, type = 'info') {
        const toast = document.createElement('div');
        toast.className = `toast ${type}`;
        
        let icon = '';
        switch (type) {
            case 'success':
                icon = '<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="20 6 9 17 4 12"></polyline></svg>';
                break;
            case 'error':
                icon = '<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="12"></line><line x1="12" y1="16" x2="12.01" y2="16"></line></svg>';
                break;
            default:
                icon = '<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="16" x2="12" y2="12"></line><line x1="12" y1="8" x2="12.01" y2="8"></line></svg>';
        }
        
        toast.innerHTML = `${icon}<span class="toast-message">${message}</span>`;
        this.elements.toastContainer.appendChild(toast);
        
        gsap.to(toast, {
            x: 0,
            opacity: 1,
            duration: 0.3,
            ease: 'power2.out'
        });
        
        setTimeout(() => {
            gsap.to(toast, {
                x: 100,
                opacity: 0,
                duration: 0.3,
                onComplete: () => toast.remove()
            });
        }, 3000);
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
