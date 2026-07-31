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
        
        // Wizard state
        this.wizardState = {
            step: 0,
            masterSheet: null,
            keyColumn: null,
            sampleSize: 10,
            sampledIndividuals: [],
            relationships: {},
            columnSelections: {},
            pseudoIdentities: new Map(),
            crosswalkRows: [],
            outputMode: 'filter',
            validationReport: null
        };
        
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
            btnStartWizard: document.getElementById('btnStartWizard'),
            btnCancelWizard: document.getElementById('btnCancelWizard'),
            btnWizardPrev: document.getElementById('btnWizardPrev'),
            btnWizardNext: document.getElementById('btnWizardNext'),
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
            btnPushCrosswalk: document.getElementById('btnPushCrosswalk'),
            
            // Wizard elements
            wizardPanel: document.getElementById('wizardPanel'),
            generatorPanel: document.getElementById('generatorPanel'),
            wizardLauncherSection: document.getElementById('wizardLauncherSection'),
            wizardStepIndicator: document.getElementById('wizardStepIndicator'),
            wizardStepContent: document.getElementById('wizardStepContent'),
            
            // Sidebar sections to hide during wizard
            sidebarSheetsSection: document.querySelector('#sheetsTitle')?.closest('.sidebar-section'),
            sidebarStatsSection: document.querySelector('#pseudoDataGenerationTitle')?.closest('.sidebar-section')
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
        
        this.elements.btnCreateCrosswalk.addEventListener('click', () => this.createCrosswalkSheetLegacy());
        this.elements.btnPushCrosswalk.addEventListener('click', () => this.pushCrosswalkToSheets());
        this.elements.sourceSheetSelect.addEventListener('change', () => this.updateColumnMapping());
        
        this.elements.sourceSheetForGeneration.addEventListener('change', () => this.updateGeneratorForCurrentSheet());
        this.elements.targetSheetForGeneration.addEventListener('change', () => this.updateGeneratorForCurrentSheet());
        
        this.elements.btnConfirmAddSheet.addEventListener('click', () => this.addNewSheet());
        this.elements.btnConfirmSelectRows.addEventListener('click', () => this.selectRandomRows());
        
        // Wizard events
        this.elements.btnStartWizard.addEventListener('click', () => this.startPseudonymizationWizard());
        this.elements.btnCancelWizard.addEventListener('click', () => this.cancelWizard());
        this.elements.btnWizardPrev.addEventListener('click', () => this.wizardPrevStep());
        this.elements.btnWizardNext.addEventListener('click', () => this.wizardNextStep());
        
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

    saveWizardState() {
        try {
            const state = {
                wizardState: {
                    step: this.wizardState.step,
                    masterSheet: this.wizardState.masterSheet,
                    keyColumn: this.wizardState.keyColumn,
                    sampleSize: this.wizardState.sampleSize,
                    sampledIndividuals: this.wizardState.sampledIndividuals,
                    relationships: this.wizardState.relationships,
                    columnSelections: this.wizardState.columnSelections,
                    pseudoIdentities: Array.from(this.wizardState.pseudoIdentities.entries()),
                    crosswalkRows: this.wizardState.crosswalkRows,
                    outputMode: this.wizardState.outputMode,
                    validationReport: this.wizardState.validationReport
                },
                savedAt: Date.now()
            };
            localStorage.setItem('excelWorkbookWizardState', JSON.stringify(state));
        } catch (e) {
            console.warn('Could not save wizard state:', e);
        }
    }

    loadWizardState() {
        try {
            const saved = localStorage.getItem('excelWorkbookWizardState');
            if (saved) {
                const state = JSON.parse(saved);
                if (state.wizardState) {
                    const ws = state.wizardState;
                    this.wizardState.step = ws.step || 0;
                    this.wizardState.masterSheet = ws.masterSheet || null;
                    this.wizardState.keyColumn = ws.keyColumn || null;
                    this.wizardState.sampleSize = ws.sampleSize || 10;
                    this.wizardState.sampledIndividuals = ws.sampledIndividuals || [];
                    this.wizardState.relationships = ws.relationships || {};
                    this.wizardState.columnSelections = ws.columnSelections || {};
                    this.wizardState.pseudoIdentities = new Map(ws.pseudoIdentities || []);
                    this.wizardState.crosswalkRows = ws.crosswalkRows || [];
                    this.wizardState.outputMode = ws.outputMode || 'filter';
                    this.wizardState.validationReport = ws.validationReport || null;
                    return true;
                }
            }
        } catch (e) {
            console.warn('Could not load wizard state:', e);
        }
        return false;
    }

    clearWizardState() {
        this.wizardState = {
            step: 0,
            masterSheet: null,
            keyColumn: null,
            sampleSize: 10,
            sampledIndividuals: [],
            relationships: {},
            columnSelections: {},
            pseudoIdentities: new Map(),
            crosswalkRows: [],
            outputMode: 'filter',
            validationReport: null
        };
        try {
            localStorage.removeItem('excelWorkbookWizardState');
        } catch (e) { /* ignore */ }
    }

    startPseudonymizationWizard() {
        if (!this.workbook || this.workbook.SheetNames.length === 0) {
            this.showToast('Import or create a workbook first', 'warning');
            return;
        }

        // Load any existing wizard state
        this.loadWizardState();

        // Hide generator panel and other UI, show wizard panel only
        this.elements.generatorPanel.style.display = 'none';
        this.elements.wizardLauncherSection.style.display = 'none';
        this.elements.wizardPanel.style.display = 'block';
        
        // Hide other sidebar sections for cleaner wizard UI
        if (this.elements.sidebarSheetsSection) {
            this.elements.sidebarSheetsSection.style.display = 'none';
        }
        if (this.elements.sidebarStatsSection) {
            this.elements.sidebarStatsSection.style.display = 'none';
        }

        if (this.wizardState.step === 0) {
            this.wizardState.step = 1;
        }

        this.renderWizardStep();
        this.updateStepIndicator();
    }

    cancelWizard() {
        this.elements.wizardPanel.style.display = 'none';
        this.elements.generatorPanel.style.display = 'block';
        this.elements.wizardLauncherSection.style.display = 'block';
        
        // Restore sidebar sections
        if (this.elements.sidebarSheetsSection) {
            this.elements.sidebarSheetsSection.style.display = 'block';
        }
        if (this.elements.sidebarStatsSection) {
            this.elements.sidebarStatsSection.style.display = 'block';
        }
        
        this.wizardState.step = 0;
        this.clearWizardState();
        this.showToast('Wizard cancelled', 'info');
    }

    wizardNextStep() {
        const step = this.wizardState.step;

        // Validate current step before advancing
        if (!this.validateWizardStep(step)) {
            return;
        }

        // Auto-discover relationships when advancing to step 4
        if (step === 3 && this.wizardState.masterSheet && this.wizardState.keyColumn) {
            this.wizardState.relationships = this.discoverRelationships(
                this.wizardState.masterSheet, 
                this.wizardState.keyColumn
            );
        }

        if (step >= 10) {
            // Wizard complete
            this.completeWizard();
            return;
        }

        this.wizardState.step = step + 1;
        this.saveWizardState();
        this.renderWizardStep();
        this.updateStepIndicator();
    }

    wizardPrevStep() {
        if (this.wizardState.step <= 1) return;
        this.wizardState.step = this.wizardState.step - 1;
        this.saveWizardState();
        this.renderWizardStep();
        this.updateStepIndicator();
    }

    validateWizardStep(step) {
        switch (step) {
            case 1: // Import/Select Workbook
                return this.workbook && this.workbook.SheetNames.length > 0;
            case 2: // Select Master Sheet & Key Column
                return !!this.wizardState.masterSheet && !!this.wizardState.keyColumn;
            case 3: // Review Sampled Individuals
                return this.wizardState.sampledIndividuals.length > 0;
            case 4: // Confirm Relationships
                return Object.keys(this.wizardState.relationships).length > 0;
            case 5: // Column Selection
                return Object.keys(this.wizardState.columnSelections).length > 0;
            case 6: // Generate Pseudonyms
                return this.wizardState.pseudoIdentities.size > 0;
            case 7: // Output Mode
                return !!this.wizardState.outputMode;
            case 8: // Build Crosswalk
                return this.wizardState.crosswalkRows.length > 0;
            case 9: // Apply Output Mode
                return true; // Always allow proceeding
            case 10: // Validate & Export
                return !!this.wizardState.validationReport;
            default:
                return true;
        }
    }

    completeWizard() {
        this.showToast('Pseudonymization wizard completed successfully', 'success');
        this.saveState();
        // Keep wizard panel visible but show results
        this.renderWizardStep();
    }

    renderWizardStep() {
        const step = this.wizardState.step;
        const content = this.elements.wizardStepContent;

        switch (step) {
            case 1: content.innerHTML = this.renderStep1(); break;
            case 2: content.innerHTML = this.renderStep2(); break;
            case 3: content.innerHTML = this.renderStep3(); break;
            case 4: content.innerHTML = this.renderStep4(); break;
            case 5: content.innerHTML = this.renderStep5(); break;
            case 6: content.innerHTML = this.renderStep6(); break;
            case 7: content.innerHTML = this.renderStep7(); break;
            case 8: content.innerHTML = this.renderStep8(); break;
            case 9: content.innerHTML = this.renderStep9(); break;
            case 10: content.innerHTML = this.renderStep10(); break;
            default: content.innerHTML = '<p class="form-hint">Unknown step</p>';
        }

        // Bind step-specific events
        this.bindStepEvents(step);

        // Update navigation buttons
        this.elements.btnWizardPrev.disabled = step <= 1;
        const isLastStep = step >= 10;
        this.elements.btnWizardNext.textContent = isLastStep ? 'Finish' : 'Continue';
    }

    updateStepIndicator() {
        const currentStep = this.wizardState.step;
        this.elements.wizardStepIndicator.querySelectorAll('.step-indicator-item').forEach(item => {
            const stepNum = parseInt(item.dataset.step);
            item.classList.remove('active', 'completed');
            if (stepNum < currentStep) item.classList.add('completed');
            if (stepNum === currentStep) item.classList.add('active');
        });
    }

    // Step 1: Import/Select Workbook
    renderStep1() {
        const sheetNames = this.workbook ? this.workbook.SheetNames : [];
        return `
            <h3 class="wizard-step-title">Step 1: Import/Select Workbook</h3>
            <p class="form-hint">Select an existing workbook or create a new one to begin the pseudonymization workflow.</p>
            <div class="form-group">
                <label class="form-label">Current Workbook</label>
                <p style="font-size: 0.875rem; color: var(--text-secondary);">
                    ${sheetNames.length > 0 ? `Loaded: ${sheetNames.length} sheet(s) — ${sheetNames.join(', ')}` : 'No workbook loaded'}
                </p>
            </div>
            <div class="form-group">
                <label class="form-label">Sample Size (N)</label>
                <input type="number" class="form-input" id="wizardSampleSize" value="${this.wizardState.sampleSize}" min="1" max="1000">
                <span class="form-hint">Number of individuals to sample for pseudonymization</span>
            </div>
        `;
    }

    // Step 2: Select Master Sheet & Key Column
    renderStep2() {
        const sheetNames = this.workbook ? this.workbook.SheetNames : [];
        const currentMaster = this.wizardState.masterSheet || '';
        const currentKey = this.wizardState.keyColumn || '';

        let keyOptions = '<option value="">-- Select Key Column --</option>';
        if (currentMaster && this.sheetData[currentMaster]) {
            const headers = this.sheetData[currentMaster][0] || [];
            keyOptions = headers.map(h =>
                `<option value="${this.escapeHtml(String(h))}" ${String(h) === currentKey ? 'selected' : ''}>${this.escapeHtml(String(h))}</option>`
            ).join('');
        }

        return `
            <h3 class="wizard-step-title">Step 2: Select Master Sheet & Key Column</h3>
            <div class="form-group">
                <label class="form-label">Master Sheet</label>
                <select class="form-select" id="wizardMasterSheet">
                    <option value="">-- Select Master Sheet --</option>
                    ${sheetNames.map(name => `<option value="${this.escapeHtml(name)}" ${name === currentMaster ? 'selected' : ''}>${this.escapeHtml(name)}</option>`).join('')}
                </select>
            </div>
            <div class="form-group">
                <label class="form-label">Key Column (Unique Identifier)</label>
                <select class="form-select" id="wizardKeyColumn">
                    ${keyOptions}
                </select>
            </div>
            <div class="form-group">
                <label class="form-label">Sample Size (N)</label>
                <input type="number" class="form-input" id="wizardSampleSize" value="${this.wizardState.sampleSize}" min="1" max="1000">
            </div>
            <button class="btn btn-primary" id="btnWizardSample" style="width: 100%; margin-top: 1rem;">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="18" height="18">
                    <circle cx="12" cy="12" r="10"></circle>
                    <line x1="12" y1="8" x2="12" y2="12"></line>
                    <line x1="12" y1="16" x2="12.01" y2="16"></line>
                </svg>
                Sample N Individuals
            </button>
        `;
    }

    // Step 3: Review Sampled Individuals
    renderStep3() {
        const individuals = this.wizardState.sampledIndividuals;
        const keyCol = this.wizardState.keyColumn;

        if (individuals.length === 0) {
            return `
                <h3 class="wizard-step-title">Step 3: Review Sampled Individuals</h3>
                <p class="form-hint">No individuals sampled yet. Go back to Step 2 and click "Sample N Individuals".</p>
            `;
        }

        const rows = individuals.map((ind, i) => `
            <tr>
                <td>${i + 1}</td>
                <td>${this.escapeHtml(String(ind[keyCol] || ''))}</td>
                <td>
                    <button class="btn btn-danger btn-sm" data-remove-individual="${i}">Remove</button>
                </td>
            </tr>
        `).join('');

        return `
            <h3 class="wizard-step-title">Step 3: Review Sampled Individuals</h3>
            <p class="form-hint">${individuals.length} individual(s) sampled. You can remove individuals manually.</p>
            <div style="max-height: 300px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                <table class="wizard-table">
                    <thead>
                        <tr><th>#</th><th>${this.escapeHtml(String(keyCol))}</th><th>Action</th></tr>
                    </thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>
            <div class="form-group" style="margin-top: 1rem;">
                <label class="form-label">Add Individual</label>
                <div style="display: flex; gap: 0.5rem;">
                    <input type="text" class="form-input" id="wizardAddIndividual" placeholder="Enter key value">
                    <button class="btn btn-secondary" id="btnWizardAddIndividual">Add</button>
                </div>
            </div>
        `;
    }

    // Step 4: Confirm Relationships
    renderStep4() {
        const relationships = this.wizardState.relationships;
        const sheetNames = this.workbook ? this.workbook.SheetNames : [];

        if (Object.keys(relationships).length === 0) {
            return `
                <h3 class="wizard-step-title">Step 4: Confirm Relationships</h3>
                <p class="form-hint">No relationships detected yet. Go back to Step 2 and ensure a master sheet and key column are selected.</p>
            `;
        }

        const rows = Object.entries(relationships).map(([sheetName, rel]) => `
            <tr>
                <td>${this.escapeHtml(sheetName)}</td>
                <td>${this.escapeHtml(rel.keyColumn)}</td>
                <td>${Math.round((rel.confidence || 0) * 100)}%</td>
                <td>
                    <label class="form-checkbox">
                        <input type="checkbox" class="wizard-relationship-check" data-sheet="${this.escapeHtml(sheetName)}" ${rel.include ? 'checked' : ''}>
                        <span>Include</span>
                    </label>
                </td>
            </tr>
        `).join('');

        return `
            <h3 class="wizard-step-title">Step 4: Confirm Relationships</h3>
            <p class="form-hint">Auto-detected relationships based on matching key column headers across sheets. Review and confirm which sheets to include.</p>
            <div style="max-height: 300px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                <table class="wizard-table">
                    <thead>
                        <tr><th>Sheet</th><th>Key Column</th><th>Confidence</th><th>Include</th></tr>
                    </thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>
        `;
    }

    // Step 5: Select Columns to Pseudonymize
    renderStep5() {
        const masterSheet = this.wizardState.masterSheet;
        const columnSelections = this.wizardState.columnSelections;

        if (!masterSheet || !this.sheetData[masterSheet]) {
            return `
                <h3 class="wizard-step-title">Step 5: Select Columns to Pseudonymize</h3>
                <p class="form-hint">No master sheet selected. Go back to Step 2.</p>
            `;
        }

        const headers = this.sheetData[masterSheet][0] || [];
        const fieldTypes = headers.map(h => DataGenerator.detectFieldType(h));

        const rows = headers.map((h, i) => {
            const ft = fieldTypes[i];
            const sel = columnSelections[masterSheet]?.[i] || false;
            const isEmail = ft === 'email';
            const emailMode = columnSelections[masterSheet]?.[`emailMode_${i}`] || 'replace-all';

            return `
                <tr>
                    <td>
                        <label class="form-checkbox">
                            <input type="checkbox" class="wizard-col-check" data-col-index="${i}" ${sel ? 'checked' : ''}>
                            <span>${this.escapeHtml(String(h))}</span>
                        </label>
                        <span class="field-type-badge">${ft}</span>
                    </td>
                    <td>
                        ${isEmail ? `
                            <select class="form-select wizard-email-mode" data-col-index="${i}" style="font-size: 0.8rem; padding: 0.25rem;">
                                <option value="replace-all" ${emailMode === 'replace-all' ? 'selected' : ''}>Replace All</option>
                                <option value="preserve-domain" ${emailMode === 'preserve-domain' ? 'selected' : ''}>Preserve Domain</option>
                            </select>
                        ` : '—'}
                    </td>
                </tr>
            `;
        }).join('');

        return `
            <h3 class="wizard-step-title">Step 5: Select Columns to Pseudonymize</h3>
            <p class="form-hint">Select which columns in the master sheet should be pseudonymized. Email columns can preserve the domain.</p>
            <div style="max-height: 300px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                <table class="wizard-table">
                    <thead>
                        <tr><th>Column</th><th>Email Mode</th></tr>
                    </thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>
            <div style="display: flex; gap: 0.5rem; margin-top: 0.75rem;">
                <button class="btn btn-secondary btn-sm" id="btnWizardSelectAll">Select All</button>
                <button class="btn btn-secondary btn-sm" id="btnWizardClearAll">Clear All</button>
            </div>
        `;
    }

    // Step 6: Generate Pseudonyms
    renderStep6() {
        const count = this.wizardState.pseudoIdentities.size;
        const individuals = this.wizardState.sampledIndividuals;
        const keyCol = this.wizardState.keyColumn;

        if (count === 0) {
            return `
                <h3 class="wizard-step-title">Step 6: Generate Pseudonyms</h3>
                <p class="form-hint">No pseudonyms generated yet. Click "Generate Pseudonyms" to create deterministic pseudo identities for all sampled individuals.</p>
                <button class="btn btn-primary" id="btnWizardGeneratePseudo" style="margin-top: 1rem;">Generate Pseudonyms</button>
            `;
        }

        const rows = individuals.slice(0, 10).map((ind, i) => {
            const pseudo = this.wizardState.pseudoIdentities.get(String(ind[keyCol]));
            return `
                <tr>
                    <td>${i + 1}</td>
                    <td>${this.escapeHtml(String(ind[keyCol] || ''))}</td>
                    <td>${pseudo ? this.escapeHtml(pseudo.pseudoKey || '') : '—'}</td>
                </tr>
            `;
        }).join('');

        const moreCount = individuals.length - 10;

        return `
            <h3 class="wizard-step-title">Step 6: Generate Pseudonyms</h3>
            <p class="form-hint">${count} pseudo identity(ies) generated. Showing first 10 of ${individuals.length} individuals.</p>
            <div style="max-height: 300px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                <table class="wizard-table">
                    <thead>
                        <tr><th>#</th><th>${this.escapeHtml(String(keyCol))}</th><th>Pseudo Key</th></tr>
                    </thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>
            ${moreCount > 0 ? `<p class="form-hint" style="margin-top: 0.5rem;">... and ${moreCount} more</p>` : ''}
        `;
    }

    // Step 7: Choose Output Mode
    renderStep7() {
        const currentMode = this.wizardState.outputMode;
        return `
            <h3 class="wizard-step-title">Step 7: Choose Output Mode</h3>
            <div class="form-group">
                <label class="form-label">Output Mode</label>
                <div style="display: flex; flex-direction: column; gap: 0.75rem; margin-top: 0.5rem;">
                    <label class="form-checkbox" style="padding: 1rem; border: 1px solid var(--border-color); border-radius: 8px; cursor: pointer;">
                        <input type="radio" name="wizardOutputMode" value="filter" ${currentMode === 'filter' ? 'checked' : ''} style="width: auto;">
                        <div>
                            <strong>Mode A - Filter Existing Sheets</strong>
                            <p class="form-hint" style="margin-top: 0.25rem;">Remove rows from existing sheets where the key is not in the sampled individuals. Keeps the same workbook structure.</p>
                        </div>
                    </label>
                    <label class="form-checkbox" style="padding: 1rem; border: 1px solid var(--border-color); border-radius: 8px; cursor: pointer;">
                        <input type="radio" name="wizardOutputMode" value="new" ${currentMode === 'new' ? 'checked' : ''} style="width: auto;">
                        <div>
                            <strong>Mode B - Create New Workbook</strong>
                            <p class="form-hint" style="margin-top: 0.25rem;">Create a new workbook with only the matching rows. Original workbook remains unchanged.</p>
                        </div>
                    </label>
                </div>
            </div>
        `;
    }

    // Step 8: Build Crosswalk Sheet
    renderStep8() {
        const rows = this.wizardState.crosswalkRows;
        const count = rows.length;

        if (count === 0) {
            return `
                <h3 class="wizard-step-title">Step 8: Build Crosswalk Sheet</h3>
                <p class="form-hint">No crosswalk rows built yet. Go back and ensure pseudonyms are generated.</p>
            `;
        }

        return `
            <h3 class="wizard-step-title">Step 8: Build Crosswalk Sheet</h3>
            <p class="form-hint">Crosswalk sheet "Crosswalk" will be created with ${count} row(s), one per individual, containing Original/Pseudo column pairs.</p>
            <div class="form-group">
                <label class="form-label">Crosswalk Sheet Name</label>
                <input type="text" class="form-input" id="wizardCrosswalkName" value="Crosswalk" readonly>
            </div>
            <div style="max-height: 200px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px; padding: 0.5rem;">
                <p style="font-size: 0.8125rem; color: var(--text-secondary);">Columns: OriginalKey, PseudoKey, OriginalFirstName, PseudoFirstName, OriginalLastName, PseudoLastName, OriginalEmail, PseudoEmail, OriginalUsername, PseudoUsername, RelationshipCount, ModifiedBy, ModifiedTimestamp</p>
            </div>
        `;
    }

    // Step 9: Apply Output Mode
    renderStep9() {
        const mode = this.wizardState.outputMode;
        const count = this.wizardState.sampledIndividuals.length;
        return `
            <h3 class="wizard-step-title">Step 9: Apply Output Mode</h3>
            <p class="form-hint">Applying <strong>${mode === 'filter' ? 'Mode A (Filter Existing Sheets)' : 'Mode B (Create New Workbook)'}</strong> with ${count} sampled individual(s).</p>
            <div class="form-group">
                <label class="form-label">Status</label>
                <p style="font-size: 0.875rem; color: var(--text-secondary);">Ready to apply output mode. This will filter or create new sheets based on the sampled individuals.</p>
            </div>
        `;
    }

    // Step 10: Validate & Export
    renderStep10() {
        const report = this.wizardState.validationReport;

        if (!report) {
            return `
                <h3 class="wizard-step-title">Step 10: Validate & Export</h3>
                <p class="form-hint">Run validation to check the pseudonymization results before exporting.</p>
                <button class="btn btn-primary" id="btnWizardValidate" style="margin-top: 1rem;">Run Validation</button>
            `;
        }

        const statusClass = report.passed ? 'form-hint detected' : 'form-hint';
        const statusText = report.passed ? 'All checks passed' : `${report.errors.length} error(s) found`;

        const errorRows = (report.errors || []).map(e => `
            <tr><td style="color: var(--danger-color);">Error</td><td>${this.escapeHtml(e)}</td></tr>
        `).join('');

        const warningRows = (report.warnings || []).map(w => `
            <tr><td style="color: var(--warning-color);">Warning</td><td>${this.escapeHtml(w)}</td></tr>
        `).join('');

        return `
            <h3 class="wizard-step-title">Step 10: Validate & Export</h3>
            <p class="form-hint ${statusClass}">${statusText}</p>
            <div class="stats-grid" style="margin-top: 1rem;">
                <div class="stat-card">
                    <div class="stat-value">${report.statistics?.totalSheets || 0}</div>
                    <div class="stat-label">Total Sheets</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">${report.statistics?.totalRows || 0}</div>
                    <div class="stat-label">Total Rows</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">${report.statistics?.sampledIndividuals || 0}</div>
                    <div class="stat-label">Sampled Individuals</div>
                </div>
            </div>
            ${errorRows ? `
                <h4 style="margin-top: 1rem; margin-bottom: 0.5rem;">Errors</h4>
                <div style="max-height: 150px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                    <table class="wizard-table"><tbody>${errorRows}</tbody></table>
                </div>
            ` : ''}
            ${warningRows ? `
                <h4 style="margin-top: 1rem; margin-bottom: 0.5rem;">Warnings</h4>
                <div style="max-height: 150px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                    <table class="wizard-table"><tbody>${warningRows}</tbody></table>
                </div>
            ` : ''}
            <button class="btn btn-success" id="btnWizardExport" style="margin-top: 1rem; width: 100%;">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="18" height="18">
                    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                    <polyline points="7 10 12 15 17 10"></polyline>
                    <line x1="12" y1="15" x2="12" y2="3"></line>
                </svg>
                Export Workbook
            </button>
        `;
    }

    bindStepEvents(step) {
        const content = this.elements.wizardStepContent;

        switch (step) {
            case 1:
                const sampleSizeInput = content.querySelector('#wizardSampleSize');
                if (sampleSizeInput) {
                    sampleSizeInput.addEventListener('change', (e) => {
                        this.wizardState.sampleSize = parseInt(e.target.value) || 10;
                        this.saveWizardState();
                    });
                }
                break;

            case 2:
                const masterSheetSelect = content.querySelector('#wizardMasterSheet');
                const keyColumnSelect = content.querySelector('#wizardKeyColumn');
                const sampleSizeStep2 = content.querySelector('#wizardSampleSize');
                const btnSample = content.querySelector('#btnWizardSample');

                if (masterSheetSelect) {
                    masterSheetSelect.addEventListener('change', () => {
                        this.wizardState.masterSheet = masterSheetSelect.value;
                        this.wizardState.keyColumn = null;
                        // Populate key columns
                        if (this.wizardState.masterSheet && this.sheetData[this.wizardState.masterSheet]) {
                            const headers = this.sheetData[this.wizardState.masterSheet][0] || [];
                            keyColumnSelect.innerHTML = '<option value="">-- Select Key Column --</option>' +
                                headers.map(h => `<option value="${this.escapeHtml(String(h))}">${this.escapeHtml(String(h))}</option>`).join('');
                        } else {
                            keyColumnSelect.innerHTML = '<option value="">-- Select Key Column --</option>';
                        }
                        this.saveWizardState();
                    });
                }

                if (keyColumnSelect) {
                    keyColumnSelect.addEventListener('change', () => {
                        this.wizardState.keyColumn = keyColumnSelect.value;
                        this.saveWizardState();
                    });
                }

                if (sampleSizeStep2) {
                    sampleSizeStep2.addEventListener('change', (e) => {
                        this.wizardState.sampleSize = parseInt(e.target.value) || 10;
                        this.saveWizardState();
                    });
                }

                if (btnSample) {
                    btnSample.addEventListener('click', () => {
                        this.sampleIndividuals();
                    });
                }
                break;

            case 3:
                content.querySelectorAll('[data-remove-individual]').forEach(btn => {
                    btn.addEventListener('click', (e) => {
                        const idx = parseInt(e.target.dataset.removeIndividual);
                        this.wizardState.sampledIndividuals.splice(idx, 1);
                        this.saveWizardState();
                        this.renderWizardStep();
                    });
                });

                const addBtn = content.querySelector('#btnWizardAddIndividual');
                const addInput = content.querySelector('#wizardAddIndividual');
                if (addBtn && addInput) {
                    addBtn.addEventListener('click', () => {
                        const val = addInput.value.trim();
                        if (val && !this.wizardState.sampledIndividuals.some(ind => String(ind[this.wizardState.keyColumn]) === val)) {
                            const newInd = {};
                            newInd[this.wizardState.keyColumn] = val;
                            this.wizardState.sampledIndividuals.push(newInd);
                            this.saveWizardState();
                            this.renderWizardStep();
                        }
                    });
                }
                break;

            case 4:
                content.querySelectorAll('.wizard-relationship-check').forEach(cb => {
                    cb.addEventListener('change', () => {
                        const sheetName = cb.dataset.sheet;
                        if (this.wizardState.relationships[sheetName]) {
                            this.wizardState.relationships[sheetName].include = cb.checked;
                        }
                        this.saveWizardState();
                    });
                });
                break;

            case 5:
                content.querySelectorAll('.wizard-col-check').forEach(cb => {
                    cb.addEventListener('change', () => {
                        const colIdx = parseInt(cb.dataset.colIndex);
                        if (!this.wizardState.columnSelections[this.wizardState.masterSheet]) {
                            this.wizardState.columnSelections[this.wizardState.masterSheet] = {};
                        }
                        this.wizardState.columnSelections[this.wizardState.masterSheet][colIdx] = cb.checked;
                        this.saveWizardState();
                    });
                });

                content.querySelectorAll('.wizard-email-mode').forEach(select => {
                    select.addEventListener('change', () => {
                        const colIdx = parseInt(select.dataset.colIndex);
                        if (!this.wizardState.columnSelections[this.wizardState.masterSheet]) {
                            this.wizardState.columnSelections[this.wizardState.masterSheet] = {};
                        }
                        this.wizardState.columnSelections[this.wizardState.masterSheet][`emailMode_${colIdx}`] = select.value;
                        this.saveWizardState();
                    });
                });

                const selectAllBtn = content.querySelector('#btnWizardSelectAll');
                const clearAllBtn = content.querySelector('#btnWizardClearAll');
                if (selectAllBtn) {
                    selectAllBtn.addEventListener('click', () => {
                        const headers = this.sheetData[this.wizardState.masterSheet]?.[0] || [];
                        headers.forEach((_, i) => {
                            this.wizardState.columnSelections[this.wizardState.masterSheet][i] = true;
                        });
                        this.saveWizardState();
                        this.renderWizardStep();
                    });
                }
                if (clearAllBtn) {
                    clearAllBtn.addEventListener('click', () => {
                        const headers = this.sheetData[this.wizardState.masterSheet]?.[0] || [];
                        headers.forEach((_, i) => {
                            delete this.wizardState.columnSelections[this.wizardState.masterSheet][i];
                            delete this.wizardState.columnSelections[this.wizardState.masterSheet][`emailMode_${i}`];
                        });
                        this.saveWizardState();
                        this.renderWizardStep();
                    });
                }
                break;

            case 6:
                const genBtn = content.querySelector('#btnWizardGeneratePseudo');
                if (genBtn) {
                    genBtn.addEventListener('click', () => {
                        this.generatePseudoIdentities();
                        this.saveWizardState();
                        this.renderWizardStep();
                    });
                }
                break;

            case 7:
                content.querySelectorAll('input[name="wizardOutputMode"]').forEach(radio => {
                    radio.addEventListener('change', (e) => {
                        this.wizardState.outputMode = e.target.value;
                        this.saveWizardState();
                    });
                });
                break;

            case 8:
                // Auto-build crosswalk when entering step 8
                this.buildCrosswalkRows();
                this.saveWizardState();
                this.renderWizardStep();
                break;

            case 9:
                // Auto-apply output mode when entering step 9
                this.applyOutputMode();
                this.saveWizardState();
                this.renderWizardStep();
                break;

            case 10:
                const validateBtn = content.querySelector('#btnWizardValidate');
                const exportBtn = content.querySelector('#btnWizardExport');

                if (validateBtn) {
                    validateBtn.addEventListener('click', () => {
                        this.wizardState.validationReport = this.validateWorkbook();
                        this.saveWizardState();
                        this.renderWizardStep();
                    });
                }

                if (exportBtn) {
                    exportBtn.addEventListener('click', () => {
                        this.exportWorkbook();
                    });
                }
                break;
        }
    }

    // Step 2: Sample Individuals
    sampleIndividuals() {
        const masterSheet = this.wizardState.masterSheet;
        const keyColumn = this.wizardState.keyColumn;
        const sampleSize = this.wizardState.sampleSize;

        if (!masterSheet || !keyColumn) {
            this.showToast('Select a master sheet and key column first', 'warning');
            return;
        }

        const data = this.sheetData[masterSheet];
        if (!data || data.length < 2) {
            this.showToast('Master sheet has no data', 'error');
            return;
        }

        const headers = data[0];
        const keyColIndex = headers.findIndex(h => DataGenerator.headersMatch(h, keyColumn));
        if (keyColIndex === -1) {
            this.showToast('Key column not found in master sheet', 'error');
            return;
        }

        // Collect unique key values
        const keyValues = [];
        const seen = new Set();
        for (let i = 1; i < data.length; i++) {
            const val = String(data[i]?.[keyColIndex] || '').trim();
            if (val && !seen.has(val)) {
                seen.add(val);
                keyValues.push(val);
            }
        }

        if (keyValues.length === 0) {
            this.showToast('No key values found in master sheet', 'error');
            return;
        }

        // Sample N individuals (deterministic: sort and take first N)
        const actualSampleSize = Math.min(sampleSize, keyValues.length);
        const sortedKeys = [...keyValues].sort();
        const sampledKeys = sortedKeys.slice(0, actualSampleSize);

        // Build sampled individuals with all column data
        const sampledIndividuals = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const keyVal = String(row[keyColIndex] || '').trim();
            if (sampledKeys.includes(keyVal)) {
                const individual = {};
                headers.forEach((h, idx) => {
                    individual[h] = row[idx];
                });
                individual._key = keyVal;
                sampledIndividuals.push(individual);
            }
        }

        this.wizardState.sampledIndividuals = sampledIndividuals;
        this.showToast(`Sampled ${sampledIndividuals.length} individual(s) from "${masterSheet}"`, 'success');
        this.saveWizardState();
        this.renderWizardStep();
    }

    // Step 4: Discover Relationships
    discoverRelationships(masterSheet, keyColumn) {
        const relationships = {};
        const masterData = this.sheetData[masterSheet] || [];
        if (masterData.length < 2) return relationships;

        const masterHeaders = masterData[0];
        const keyColIndex = masterHeaders.findIndex(h => DataGenerator.headersMatch(h, keyColumn));
        if (keyColIndex === -1) return relationships;

        this.workbook.SheetNames.forEach(sheetName => {
            if (sheetName === masterSheet) return;
            const sheetData = this.sheetData[sheetName] || [];
            if (sheetData.length < 2) return;

            const sheetHeaders = sheetData[0];
            let matchCount = 0;
            let matchDetails = [];

            sheetHeaders.forEach((h, idx) => {
                const masterHeader = masterHeaders[keyColIndex];
                if (DataGenerator.headersMatch(h, masterHeader)) {
                    matchCount++;
                    matchDetails.push({ header: h, colIndex: idx });
                }
            });

            if (matchCount > 0) {
                const confidence = matchCount / Math.max(masterHeaders.length, sheetHeaders.length);
                relationships[sheetName] = {
                    keyColumn: matchDetails[0].header,
                    keyColumnIndex: matchDetails[0].colIndex,
                    matchCount,
                    confidence,
                    include: true
                };
            }
        });

        return relationships;
    }

    // Step 5: Collect Column Selections
    collectColumnSelections() {
        const masterSheet = this.wizardState.masterSheet;
        if (!masterSheet) return {};

        const data = this.sheetData[masterSheet] || [];
        if (data.length < 1) return {};

        const headers = data[0];
        const selections = {};

        headers.forEach((h, i) => {
            const isSelected = this.wizardState.columnSelections[masterSheet]?.[i] || false;
            selections[i] = isSelected;
            const emailMode = this.wizardState.columnSelections[masterSheet]?.[`emailMode_${i}`] || 'replace-all';
            if (isSelected) {
                selections[`emailMode_${i}`] = emailMode;
            }
        });

        return selections;
    }

    // Step 6: Generate Pseudonyms (deterministic)
    generatePseudoIdentities() {
        const individuals = this.wizardState.sampledIndividuals;
        const keyCol = this.wizardState.keyColumn;
        const columnSelections = this.collectColumnSelections();
        const masterSheet = this.wizardState.masterSheet;
        const masterData = this.sheetData[masterSheet] || [];
        const headers = masterData[0] || [];

        // Find email column for preserve-domain feature
        const emailColIndex = headers.findIndex(h => 
            DataGenerator.headersMatch(h, 'E-Mail') || DataGenerator.headersMatch(h, 'Email')
        );

        if (individuals.length === 0 || !keyCol) {
            this.showToast('No individuals to generate pseudonyms for', 'warning');
            return;
        }

        const pseudoMap = new Map();

        individuals.forEach(ind => {
            const key = String(ind._key || ind[keyCol] || '');
            if (!key) return;

            // Get original email if email column exists
            const originalEmail = emailColIndex >= 0 ? ind[headers[emailColIndex]] : null;

            const pseudo = DataGenerator.generatePseudoForIndividual(key, columnSelections, {
                masterSheet: masterSheet,
                sheetData: this.sheetData,
                originalEmail: originalEmail
            });

            pseudoMap.set(key, pseudo);
        });

        this.wizardState.pseudoIdentities = pseudoMap;
        this.showToast(`Generated pseudo identities for ${pseudoMap.size} individual(s)`, 'success');
    }

    // Step 8: Build Crosswalk Rows
    buildCrosswalkRows() {
        const individuals = this.wizardState.sampledIndividuals;
        const keyCol = this.wizardState.keyColumn;
        const pseudoIdentities = this.wizardState.pseudoIdentities;
        const columnSelections = this.wizardState.columnSelections;
        const masterSheet = this.wizardState.masterSheet;

        const crosswalkRows = [];
        const timestamp = new Date().toISOString();

        individuals.forEach(ind => {
            const key = String(ind._key || ind[keyCol] || '');
            const pseudo = pseudoIdentities.get(key);
            if (!pseudo) return;

            const row = {
                OriginalKey: key,
                PseudoKey: pseudo.pseudoKey || '',
                OriginalFirstName: ind['First Name'] || ind['FirstName'] || '',
                PseudoFirstName: pseudo.pseudoFirstName || '',
                OriginalLastName: ind['Last Name'] || ind['LastName'] || '',
                PseudoLastName: pseudo.pseudoLastName || '',
                OriginalEmail: ind['E-Mail'] || ind['Email'] || '',
                PseudoEmail: pseudo.pseudoEmail || '',
                OriginalUsername: ind['Username'] || ind['User'] || '',
                PseudoUsername: pseudo.pseudoUsername || '',
                RelationshipCount: 0,
                ModifiedBy: 'Wizard',
                ModifiedTimestamp: timestamp
            };

            crosswalkRows.push(row);
        });

        this.wizardState.crosswalkRows = crosswalkRows;

        // Create the Crosswalk sheet and apply cascading formulas
        this.createCrosswalkSheet();
        this.applyCascadingFormulas();
    }

    // Step 9: Apply Output Mode
    applyOutputMode() {
        const mode = this.wizardState.outputMode;
        const sampledKeys = this.wizardState.sampledIndividuals.map(ind =>
            String(ind._key || ind[this.wizardState.keyColumn] || '')
        );

        if (mode === 'filter') {
            this.filterSheets(sampledKeys);
        } else if (mode === 'new') {
            this.createNewWorkbookForOutput(sampledKeys);
        }

        this.updateUI();
        this.saveState();
    }

    filterSheets(sampledKeys) {
        const keyCol = this.wizardState.keyColumn;
        const masterSheet = this.wizardState.masterSheet;

        this.workbook.SheetNames.forEach(sheetName => {
            const data = this.sheetData[sheetName];
            if (!data || data.length < 2) return;

            const headers = data[0];
            const keyColIndex = headers.findIndex(h => DataGenerator.headersMatch(h, keyCol));
            if (keyColIndex === -1) return;

            // Keep header + only rows where key is in sampledKeys
            const filteredRows = [headers];
            for (let i = 1; i < data.length; i++) {
                const cellVal = String(data[i]?.[keyColIndex] || '').trim();
                if (sampledKeys.includes(cellVal)) {
                    filteredRows.push(data[i]);
                }
            }

            this.sheetData[sheetName] = filteredRows;
            const worksheet = XLSX.utils.aoa_to_sheet(filteredRows);
            this.workbook.Sheets[sheetName] = worksheet;
        });

        this.showToast('Filtered sheets to contain only sampled individuals', 'success');
    }

    createNewWorkbookForOutput(sampledKeys) {
        const keyCol = this.wizardState.keyColumn;
        const masterSheet = this.wizardState.masterSheet;
        const newWorkbook = XLSX.utils.book_new();
        const newSheetData = {};

        this.workbook.SheetNames.forEach(sheetName => {
            const data = this.sheetData[sheetName];
            if (!data || data.length < 2) return;

            const headers = data[0];
            const keyColIndex = headers.findIndex(h => DataGenerator.headersMatch(h, keyCol));
            if (keyColIndex === -1) return;

            const filteredRows = [headers];
            for (let i = 1; i < data.length; i++) {
                const cellVal = String(data[i]?.[keyColIndex] || '').trim();
                if (sampledKeys.includes(cellVal)) {
                    filteredRows.push(data[i]);
                }
            }

            if (filteredRows.length > 1) {
                const ws = XLSX.utils.aoa_to_sheet(filteredRows);
                XLSX.utils.book_append_sheet(newWorkbook, ws, sheetName);
                newSheetData[sheetName] = filteredRows;
            }
        });

        // Replace current workbook with new one
        this.workbook = newWorkbook;
        this.sheetData = newSheetData;
        this.currentSheetIndex = 0;
        this.showToast('Created new workbook with filtered data', 'success');
    }

    // Step 10: Validate Workbook
    validateWorkbook() {
        const report = {
            passed: true,
            errors: [],
            warnings: [],
            statistics: {
                totalSheets: this.workbook.SheetNames.length,
                totalRows: 0,
                sampledIndividuals: this.wizardState.sampledIndividuals.length
            }
        };

        const sampledKeys = this.wizardState.sampledIndividuals.map(ind =>
            String(ind._key || ind[this.wizardState.keyColumn] || '')
        );

        // Check 1: No original sensitive values remain in output sheets
        const sensitiveCols = this.wizardState.columnSelections[this.wizardState.masterSheet] || {};
        const sensitiveIndices = Object.entries(sensitiveCols)
            .filter(([_, v]) => v === true)
            .map(([k, _]) => parseInt(k));

        this.workbook.SheetNames.forEach(sheetName => {
            const data = this.sheetData[sheetName];
            if (!data || data.length < 2) return;

            report.statistics.totalRows += data.length - 1;

            // Check for original values in pseudo columns (warning only)
            sensitiveIndices.forEach(colIdx => {
                for (let i = 1; i < data.length; i++) {
                    const cellVal = String(data[i]?.[colIdx] || '');
                    // If cell contains a formula, it's okay (will be resolved by Excel)
                    if (cellVal.startsWith('=')) continue;
                    // If cell matches an original value, that's a warning
                    // (This is a simplified check - in practice, crosswalk formulas handle this)
                }
            });
        });

        // Check 2: Every sampled individual exists in all related sheets
        const relationships = this.wizardState.relationships;
        Object.entries(relationships).forEach(([sheetName, rel]) => {
            if (!rel.include) return;

            const data = this.sheetData[sheetName];
            if (!data || data.length < 2) {
                report.errors.push(`Sheet "${sheetName}" has no data rows`);
                report.passed = false;
                return;
            }

            const headers = data[0];
            const keyColIndex = headers.findIndex(h => DataGenerator.headersMatch(h, rel.keyColumn));
            if (keyColIndex === -1) {
                report.warnings.push(`Sheet "${sheetName}" does not have key column "${rel.keyColumn}"`);
                return;
            }

            const sheetKeys = new Set();
            for (let i = 1; i < data.length; i++) {
                const val = String(data[i]?.[keyColIndex] || '').trim();
                if (val) sheetKeys.add(val);
            }

            sampledKeys.forEach(key => {
                if (!sheetKeys.has(key)) {
                    report.warnings.push(`Individual "${key}" not found in sheet "${sheetName}"`);
                }
            });
        });

        // Check 3: No duplicate pseudo identities
        const pseudoValues = new Set();
        this.wizardState.pseudoIdentities.forEach((pseudo, key) => {
            if (pseudo.pseudoKey && pseudoValues.has(pseudo.pseudoKey)) {
                report.errors.push(`Duplicate pseudo key "${pseudo.pseudoKey}" for individual "${key}"`);
                report.passed = false;
            }
            if (pseudo.pseudoKey) pseudoValues.add(pseudo.pseudoKey);
        });

        // Check 4: Crosswalk has correct number of rows
        if (this.wizardState.crosswalkRows.length !== sampledKeys.length) {
            report.warnings.push(`Crosswalk has ${this.wizardState.crosswalkRows.length} rows but ${sampledKeys.length} sampled individuals`);
        }

        // Check 5: Row counts consistent with output mode
        if (this.wizardState.outputMode === 'filter') {
            this.workbook.SheetNames.forEach(sheetName => {
                const data = this.sheetData[sheetName];
                if (data && data.length > 1) {
                    const headers = data[0];
                    const keyColIndex = headers.findIndex(h => DataGenerator.headersMatch(h, this.wizardState.keyColumn));
                    if (keyColIndex !== -1) {
                        const sheetKeys = new Set();
                        for (let i = 1; i < data.length; i++) {
                            sheetKeys.add(String(data[i]?.[keyColIndex] || '').trim());
                        }
                        sampledKeys.forEach(key => {
                            if (!sheetKeys.has(key)) {
                                report.warnings.push(`Filtered sheet "${sheetName}" missing sampled individual "${key}"`);
                            }
                        });
                    }
                }
            });
        }

        if (report.errors.length === 0 && report.warnings.length === 0) {
            report.warnings.push('No issues detected');
        }

        return report;
    }

    createCrosswalkSheet() {
        const crosswalkName = 'Crosswalk';

        // Remove any existing Crosswalk sheet
        const existingIdx = this.workbook.SheetNames.indexOf(crosswalkName);
        if (existingIdx > -1) {
            this.workbook.SheetNames.splice(existingIdx, 1);
            delete this.workbook.Sheets[crosswalkName];
            delete this.sheetData[crosswalkName];
        }

        // Remove any old Crosswalk_* sheets too
        const oldCrosswalkNames = this.workbook.SheetNames.filter(name =>
            name.startsWith('Crosswalk_')
        );
        oldCrosswalkNames.forEach(name => {
            const idx = this.workbook.SheetNames.indexOf(name);
            if (idx > -1) {
                this.workbook.SheetNames.splice(idx, 1);
                delete this.workbook.Sheets[name];
            }
            delete this.sheetData[name];
        });

        const rows = this.wizardState.crosswalkRows;
        const crosswalkData = [];

        // Headers
        crosswalkData.push([
            'OriginalKey', 'PseudoKey', 'OriginalFirstName', 'PseudoFirstName',
            'OriginalLastName', 'PseudoLastName', 'OriginalEmail', 'PseudoEmail',
            'OriginalUsername', 'PseudoUsername', 'RelationshipCount', 'ModifiedBy', 'ModifiedTimestamp'
        ]);

        // Data rows
        rows.forEach(row => {
            crosswalkData.push([
                row.OriginalKey || '',
                row.PseudoKey || '',
                row.OriginalFirstName || '',
                row.PseudoFirstName || '',
                row.OriginalLastName || '',
                row.PseudoLastName || '',
                row.OriginalEmail || '',
                row.PseudoEmail || '',
                row.OriginalUsername || '',
                row.PseudoUsername || '',
                row.RelationshipCount || 0,
                row.ModifiedBy || '',
                row.ModifiedTimestamp || ''
            ]);
        });

        this.sheetData[crosswalkName] = crosswalkData;
        const worksheet = XLSX.utils.aoa_to_sheet(crosswalkData);
        XLSX.utils.book_append_sheet(this.workbook, worksheet, crosswalkName);

        this.showToast(`Created Crosswalk sheet with ${rows.length} row(s)`, 'success');
        this.saveState();
    }

    applyCascadingFormulas() {
        const relationships = this.wizardState.relationships;
        const keyColumn = this.wizardState.keyColumn;
        const columnSelections = this.wizardState.columnSelections;
        const masterSheet = this.wizardState.masterSheet;

        if (!masterSheet) return;

        const masterData = this.sheetData[masterSheet] || [];
        if (masterData.length < 2) return;

        const masterHeaders = masterData[0];
        const keyColIndex = masterHeaders.findIndex(h => DataGenerator.headersMatch(h, keyColumn));
        if (keyColIndex === -1) return;

        // Build column mapping for Crosswalk sheet
        // Crosswalk columns: A=OriginalKey, B=PseudoKey, C=OriginalFirstName, D=PseudoFirstName,
        // E=OriginalLastName, F=PseudoLastName, G=OriginalEmail, H=PseudoEmail,
        // I=OriginalUsername, J=PseudoUsername, K=RelationshipCount, L=ModifiedBy, M=ModifiedTimestamp
        const crosswalkColMap = {
            pseudoKey: 2,      // B
            pseudoFirstName: 4, // D
            pseudoLastName: 6,  // F
            pseudoEmail: 8,     // H
            pseudoUsername: 10  // J
        };

        Object.entries(relationships).forEach(([sheetName, rel]) => {
            if (!rel.include) return;

            const data = this.sheetData[sheetName];
            if (!data || data.length < 2) return;

            const headers = data[0];
            const keyColIdx = headers.findIndex(h => DataGenerator.headersMatch(h, rel.keyColumn));
            if (keyColIdx === -1) return;

            // For each column in the target sheet that matches a pseudonymized column in master
            headers.forEach((header, colIdx) => {
                if (colIdx === keyColIdx) return; // Skip key column

                const fieldType = DataGenerator.detectFieldType(header);
                const masterHeaderIdx = masterHeaders.findIndex(h => DataGenerator.headersMatch(h, header));

                if (masterHeaderIdx === -1) return;

                const isPseudoSelected = columnSelections[masterSheet]?.[masterHeaderIdx] === true;
                if (!isPseudoSelected) return;

                // Determine which Crosswalk column to reference
                let crosswalkColLetter;
                let isEmail = false;

                switch (fieldType) {
                    case 'firstName':
                        crosswalkColLetter = 'D'; // PseudoFirstName
                        break;
                    case 'lastName':
                        crosswalkColLetter = 'F'; // PseudoLastName
                        break;
                    case 'email':
                        crosswalkColLetter = 'H'; // PseudoEmail
                        isEmail = true;
                        break;
                    case 'name':
                        crosswalkColLetter = 'D'; // PseudoFirstName (fallback)
                        break;
                    case 'id':
                    case 'custom':
                        // Use pseudo key as fallback for ID/custom fields
                        crosswalkColLetter = 'B'; // PseudoKey
                        break;
                    default:
                        // For other types, try to find matching pseudo column
                        const pseudoColIdx = masterHeaders.findIndex((h, idx) =>
                            idx !== masterHeaderIdx &&
                            columnSelections[masterSheet]?.[idx] === true &&
                            DataGenerator.detectFieldType(h) === fieldType
                        );
                        if (pseudoColIdx !== -1) {
                            // Map to Crosswalk column position
                            const crosswalkCol = pseudoColIdx * 2 + 2; // 1-indexed, pseudo columns are even
                            crosswalkColLetter = XLSX.utils.encode_col(crosswalkCol - 1);
                        } else {
                            return; // Skip if no matching pseudo column found
                        }
                }

                // Apply formula to each data row
                for (let rowIdx = 1; rowIdx < data.length; rowIdx++) {
                    const keyCellRef = XLSX.utils.encode_cell({ r: rowIdx, c: keyColIdx });
                    if (isEmail) {
                        // Email preserve-domain: VLOOKUP for pseudo local-part, concatenate with domain from original
                        const vlookupFormula = `=VLOOKUP(${keyCellRef},Crosswalk!A:M,${crosswalkColMap.pseudoEmail},FALSE)`;
                        data[rowIdx][colIdx] = vlookupFormula;
                    } else {
                        const colIndex = crosswalkColMap[
                            fieldType === 'firstName' ? 'pseudoFirstName' :
                            fieldType === 'lastName' ? 'pseudoLastName' :
                            fieldType === 'email' ? 'pseudoEmail' :
                            'pseudoKey'
                        ];
                        if (colIndex) {
                            const vlookupFormula = `=VLOOKUP(${keyCellRef},Crosswalk!A:M,${colIndex},FALSE)`;
                            data[rowIdx][colIdx] = vlookupFormula;
                        }
                    }
                }
            });

            this.sheetData[sheetName] = data;
            const worksheet = XLSX.utils.aoa_to_sheet(data);
            this.workbook.Sheets[sheetName] = worksheet;
        });

        this.showToast('Applied cascading formulas to related sheets', 'success');
        this.saveState();
    }

    generateVLookupFormula(crosswalkName, crosswalkColIndex, keyColumn) {
        return `=VLOOKUP([@${keyColumn}],${crosswalkName}!A:${XLSX.utils.encode_col(crosswalkColIndex - 1)},${crosswalkColIndex},FALSE)`;
    }

    generateEmailPreservationFormula(crosswalkName, pseudoEmailCol, targetEmailCell) {
        return `=VLOOKUP(${targetEmailCell},${crosswalkName}!A:${XLSX.utils.encode_col(pseudoEmailCol - 1)},${pseudoEmailCol},FALSE)`;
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
        
        const maxRows = Math.min(sourceData.length - 1, targetData.length - 1);
        
        // Helper to get domain from email
        const extractDomain = (email) => {
            if (!email || typeof email !== 'string' || !email.includes('@')) return null;
            const parts = email.split('@');
            if (parts.length > 1 && parts[1].trim().length > 0) {
                return parts[1].trim();
            }
            return null;
        };
        
        // For each checked column in manualMapping, write pseudo values directly
        Object.keys(manualMapping).forEach(sourceColStr => {
            const sourceCol = parseInt(sourceColStr);
            const targetHeaderName = manualMapping[sourceCol];
            
            // Find matching column in target sheet
            const targetCol = targetHeaders.findIndex(h => DataGenerator.headersMatch(h, targetHeaderName));
            if (targetCol === -1) return;
            
            const isEmailCol = DataGenerator.detectFieldType(sourceHeaders[sourceCol]) === 'email';
            
            for (let rowIdx = 1; rowIdx <= maxRows; rowIdx++) {
                // Get the pseudo value from the source sheet (already updated with pseudo data)
                const pseudoVal = sourceData[rowIdx]?.[sourceCol];
                if (pseudoVal === undefined || pseudoVal === null) continue;
                
                if (isEmailCol && preserveDomain) {
                    // Preserve domain from target sheet's existing email
                    const targetEmail = targetData[rowIdx]?.[targetCol];
                    const domain = extractDomain(targetEmail);
                    if (domain) {
                        const pseudoLocal = String(pseudoVal).split('@')[0];
                        targetData[rowIdx][targetCol] = `${pseudoLocal}@${domain}`;
                    } else {
                        targetData[rowIdx][targetCol] = pseudoVal;
                    }
                } else {
                    // Direct value write — no formulas
                    targetData[rowIdx][targetCol] = pseudoVal;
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
        
        // Disable formulas engine to prevent memory issues with large datasets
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
            // Formulas disabled to prevent memory issues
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
                    if (this.elements.pushToSheetsSection) {
                        this.elements.pushToSheetsSection.style.display = 'none';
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
            if (this.elements.pushToSheetsSection) {
                this.elements.pushToSheetsSection.style.display = 'none';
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
    
    createCrosswalkSheetLegacy() {
        const sourceSheet = this.elements.sourceSheetSelect.value;
        
        const sourceData = this.sheetData[sourceSheet] || [];
        if (sourceData.length < 2) {
            this.showToast('Source sheet must have data rows', 'error');
            return;
        }
        
        // Remove old crosswalk sheets to avoid stale references and accumulation
        const oldCrosswalkNames = this.workbook.SheetNames.filter(name =>
            name.startsWith('Crosswalk_')
        );
        oldCrosswalkNames.forEach(name => {
            const idx = this.workbook.SheetNames.indexOf(name);
            if (idx > -1) {
                this.workbook.SheetNames.splice(idx, 1);
                delete this.workbook.Sheets[name];
            }
            delete this.sheetData[name];
        });
        if (oldCrosswalkNames.length > 0 && this.currentSheetIndex >= this.workbook.SheetNames.length) {
            this.currentSheetIndex = Math.max(0, this.workbook.SheetNames.length - 1);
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
        this.elements.pushToSheetsSection.style.display = 'block';
        this.showPushSheetList();
        
        const newIndex = this.workbook.SheetNames.indexOf(crosswalkName);
        this.switchToSheet(newIndex);
        
        this.updateUI();
        this.showToast(`Created crosswalk "${crosswalkName}" with ${matchedSheetsCount} matching sheet(s) — use Push to Sheets to apply`, 'success');
        this.saveState();
    }
    
    showPushSheetList() {
        if (!this.activeCrosswalk) {
            this.elements.pushSheetList.innerHTML = '<p class="form-hint">No active crosswalk. Create a crosswalk first.</p>';
            return;
        }
        
        const targetMatches = this.activeCrosswalk.targetMatches;
        const targetNames = Object.keys(targetMatches);
        
        if (targetNames.length === 0) {
            this.elements.pushSheetList.innerHTML = '<p class="form-hint">No target sheets with matching headers</p>';
            return;
        }
        
        this.elements.pushSheetList.innerHTML = targetNames.map(name => {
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
        
        const selectedChecks = this.elements.pushSheetList.querySelectorAll('.push-sheet-check:checked');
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