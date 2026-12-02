// IE-Excel Pro v2.0 — Excel Bağlantı ve Veri Modülü
const ExcelConn = {
    mappingConfigs: {
        'oee': [
            { label: 'Vardiya Süresi Hücresi (Shift)', id: 'map-oee-shift', default: 'B3' },
            { label: 'Planlı Duruşlar Hücresi (Breaks)', id: 'map-oee-breaks', default: 'B4' },
            { label: 'Plansız Duruşlar Hücresi (Downtime)', id: 'map-oee-downtime', default: 'B6' },
            { label: 'Çevrim Süresi Hücresi (Cycle Time)', id: 'map-oee-cycle', default: 'B8' },
            { label: 'Toplam Üretilen Hücresi (Produced)', id: 'map-oee-produced', default: 'B9' },
            { label: 'Hatalı Ürün Hücresi (Defects)', id: 'map-oee-defects', default: 'B10' }
        ],
        'eoq': [
            { label: 'Yıllık Talep Hücresi (D)', id: 'map-eoq-d', default: 'B3' },
            { label: 'Hazırlık Maliyeti Hücresi (S)', id: 'map-eoq-s', default: 'B4' },
            { label: 'Elde Tutma Maliyeti Hücresi (H)', id: 'map-eoq-h', default: 'B5' }
        ],
        'forecast': [
            { label: '1. Dönem Hücresi', id: 'map-fc-p1', default: 'B3' },
            { label: '2. Dönem Hücresi', id: 'map-fc-p2', default: 'B4' },
            { label: '3. Dönem Hücresi', id: 'map-fc-p3', default: 'B5' },
            { label: '4. Dönem Hücresi', id: 'map-fc-p4', default: 'B6' }
        ],
        'pert': [
            { label: 'İyimser Süre Hücresi (o)', id: 'map-pert-o', default: 'B3' },
            { label: 'En Olası Süre Hücresi (m)', id: 'map-pert-m', default: 'B4' },
            { label: 'Kötümser Süre Hücresi (p)', id: 'map-pert-p', default: 'B5' }
        ],
        'queue': [
            { label: 'Geliş Oranı Hücresi (λ)', id: 'map-q-lambda', default: 'B3' },
            { label: 'Servis Oranı Hücresi (μ)', id: 'map-q-mu', default: 'B4' }
        ]
    },

    async promptOpenFile() {
        if (window.electronAPI && window.electronAPI.openFile) {
            const filePath = await window.electronAPI.openFile();
            if (filePath) {
                this.loadFile(filePath);
            }
        } else {
            showToast("Dosya seçimi sadece masaüstü sürümünde kullanılabilir.", true);
        }
    },

    init() {
        const selectExcelBtn = document.getElementById('btn-select-excel');
        const removeExcelBtn = document.getElementById('btn-remove-excel');
        const sheetSelect = document.getElementById('excel-sheet-select');
        const statusBadge = document.getElementById('excel-connection-status');
        const welcomeUploadBtn = document.getElementById('welcome-btn-upload-excel');

        if (selectExcelBtn) {
            selectExcelBtn.addEventListener('click', () => this.promptOpenFile());
        }

        if (statusBadge) {
            statusBadge.style.cursor = 'pointer';
            statusBadge.title = 'Excel Dosyası Seç / Bağla';
            statusBadge.addEventListener('click', () => this.promptOpenFile());
        }

        if (welcomeUploadBtn) {
            welcomeUploadBtn.addEventListener('click', () => this.promptOpenFile());
        }

        // Global Drag & Drop Excel File Support
        window.addEventListener('dragover', (e) => {
            e.preventDefault();
            e.stopPropagation();
        });

        window.addEventListener('drop', async (e) => {
            e.preventDefault();
            e.stopPropagation();
            if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                const file = e.dataTransfer.files[0];
                const ext = file.name.split('.').pop().toLowerCase();
                if (['xlsx', 'xls', 'csv'].includes(ext)) {
                    if (file.path) {
                        this.loadFile(file.path);
                    }
                } else {
                    showToast("Lütfen sadece Excel (.xlsx, .xls) veya CSV dosyası yükleyin.", true);
                }
            }
        });

        if (removeExcelBtn) {
            removeExcelBtn.addEventListener('click', () => {
                this.unloadFile();
            });
        }

        if (sheetSelect) {
            sheetSelect.addEventListener('change', (e) => {
                AppState.activeSheetIndex = parseInt(e.target.value) || 0;
                this.renderPreviewGrid();
                
                // Reconfigure lookup selector options if connected
                if (AppState.lookupSource === 'loaded') {
                    if (typeof configureLookupUI === 'function') configureLookupUI();
                    if (typeof updateLookupFormula === 'function') updateLookupFormula();
                }
            });
        }

        // Modal Events
        const closeMapBtn = document.getElementById('btn-close-map-modal');
        if (closeMapBtn) closeMapBtn.addEventListener('click', () => this.closeMappingModal());
        const cancelMapBtn = document.getElementById('btn-cancel-mapping');
        if (cancelMapBtn) cancelMapBtn.addEventListener('click', () => this.closeMappingModal());
        const applyMapBtn = document.getElementById('btn-apply-mapping');
        if (applyMapBtn) applyMapBtn.addEventListener('click', () => this.applyMappingData());

        // Map buttons in calculators
        const mapButtons = ['btn-map-oee', 'btn-map-eoq', 'btn-map-forecast', 'btn-map-pert', 'btn-map-queue'];
        mapButtons.forEach(id => {
            const btn = document.getElementById(id);
            if (btn) {
                btn.addEventListener('click', () => {
                    this.openMappingModal(AppState.activeCalc);
                });
            }
        });

        // Auto-Sync File Watcher event listener
        if (window.electronAPI && typeof window.electronAPI.onFileChanged === 'function') {
            window.electronAPI.onFileChanged((changedPath) => {
                if (AppState.loadedExcelData && AppState.loadedExcelData.filePath === changedPath) {
                    this.loadFile(changedPath, { silent: true });
                }
            });
        }
    },

    async loadFile(filePath, options = {}) {
        const isSilent = options.silent === true;
        if (!isSilent) {
            showToast("Excel dosyası okunuyor...");
        } else {
            showToast("🔄 Excel dosyası güncellendi, veriler canlı yenilendi!");
        }

        const result = await window.electronAPI.readFile(filePath);

        if (result.success) {
            const previousSheetIdx = AppState.activeSheetIndex || 0;
            AppState.setExcelData(result.data);

            // Start watching file for live changes
            if (window.electronAPI && typeof window.electronAPI.startWatchFile === 'function') {
                window.electronAPI.startWatchFile(filePath);
            }
            
            // Update top status dot
            const statusBadge = document.getElementById('excel-connection-status');
            if (statusBadge) {
                statusBadge.innerHTML = `
                    <span class="status-indicator-dot green" style="box-shadow: 0 0 8px #10b981;"></span>
                    <span class="status-text">Excel: ${AppState.loadedExcelData.fileName}</span>
                `;
            }
            
            // Show file details panel
            const selectBtn = document.getElementById('btn-select-excel');
            if (selectBtn) selectBtn.classList.add('hidden');
            const detailsBlock = document.getElementById('excel-details-block');
            if (detailsBlock) detailsBlock.classList.remove('hidden');
            const fileNameEl = document.getElementById('loaded-file-name');
            if (fileNameEl) fileNameEl.textContent = AppState.loadedExcelData.fileName;

            // Fills sheets select options
            const sheetSelect = document.getElementById('excel-sheet-select');
            if (sheetSelect) {
                sheetSelect.innerHTML = '';
                AppState.loadedExcelData.sheets.forEach((sheet, index) => {
                    const opt = document.createElement('option');
                    opt.value = String(index);
                    opt.textContent = sheet.name;
                    sheetSelect.appendChild(opt);
                });
                if (previousSheetIdx < AppState.loadedExcelData.sheets.length) {
                    sheetSelect.value = String(previousSheetIdx);
                    AppState.activeSheetIndex = previousSheetIdx;
                }
            }

            this.renderPreviewGrid();

            // Reconfigure lookup selector options if connected
            if (AppState.lookupSource === 'loaded') {
                if (typeof configureLookupUI === 'function') configureLookupUI();
                if (typeof updateLookupFormula === 'function') updateLookupFormula();
            }

            if (!isSilent) {
                showToast("Excel dosyası başarıyla bağlandı! (Canlı izleme aktif)");
            }
        } else {
            showToast("Dosya okuma hatası: " + result.error, true);
        }
    },

    unloadFile() {
        if (window.electronAPI && typeof window.electronAPI.stopWatchFile === 'function') {
            window.electronAPI.stopWatchFile();
        }

        AppState.clearExcelData();

        // Reset top status dot
        const statusBadge = document.getElementById('excel-connection-status');
        if (statusBadge) {
            statusBadge.innerHTML = `
                <span class="status-indicator-dot red"></span>
                <span class="status-text">Excel Dosyası Bağlı Değil</span>
            `;
        }

        const selectBtn = document.getElementById('btn-select-excel');
        if (selectBtn) selectBtn.classList.remove('hidden');
        const detailsBlock = document.getElementById('excel-details-block');
        if (detailsBlock) detailsBlock.classList.add('hidden');

        // Reset lookup source to static if it was set to loaded
        const srcSelect = document.getElementById('lookup-source-select');
        if (srcSelect && srcSelect.value === 'loaded') {
            srcSelect.value = 'static';
            AppState.lookupSource = 'static';
            if (typeof configureLookupUI === 'function') configureLookupUI();
            if (typeof updateLookupFormula === 'function') updateLookupFormula();
        }

        // Reset preview table
        const table = document.getElementById('excel-import-preview-table');
        if (table) {
            table.innerHTML = `
                <thead>
                    <tr>
                        <th style="min-width: 50px;"></th>
                        <th>A</th>
                        <th>B</th>
                        <th>C</th>
                        <th>D</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td colspan="5" style="text-align: center; padding: 2rem; color: var(--text-secondary);">
                            Henüz bir Excel dosyası yüklenmedi.
                        </td>
                    </tr>
                </tbody>
            `;
        }
        showToast("Bağlantı kesildi.");
    },

    renderPreviewGrid() {
        if (!AppState.loadedExcelData) return;
        const sheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        const sheetTitleEl = document.getElementById('sheet-preview-title');
        if (sheetTitleEl) sheetTitleEl.textContent = `${sheet.name} Önizlemesi`;

        const table = document.getElementById('excel-import-preview-table');
        if (!table) return;
        table.innerHTML = '';

        // Max display 15 rows, 6 columns for preview
        const colsCount = 6;
        const rowsCount = Math.min(15, sheet.rows.length);

        // Create column indices (A, B, C, D...)
        const headerTr = document.createElement('tr');
        headerTr.innerHTML = '<th></th>';
        for (let c = 0; c < colsCount; c++) {
            headerTr.insertAdjacentHTML('beforeend', `<th>${this.getColName(c + 1)}</th>`);
        }
        table.appendChild(headerTr);

        for (let r = 0; r < rowsCount; r++) {
            const rowData = sheet.rows[r];
            const tr = document.createElement('tr');
            tr.insertAdjacentHTML('beforeend', `<td class="col-idx">${r + 1}</td>`);

            for (let c = 0; c < colsCount; c++) {
                const val = (rowData && rowData[c] !== undefined) ? rowData[c] : '';
                const td = document.createElement('td');
                td.textContent = String(val);
                tr.appendChild(td);
            }
            table.appendChild(tr);
        }
    },

    getColName(index) {
        return String.fromCharCode(64 + index);
    },

    parseCoordinates(coordStr) {
        const trimmed = coordStr.toUpperCase().replace(/\s/g, '');
        const match = trimmed.match(/^([A-Z]+)([0-9]+)$/);
        if (!match) return null;

        const colLetters = match[1];
        const rowNum = parseInt(match[2]);

        let colIdx = 0;
        for (let i = 0; i < colLetters.length; i++) {
            colIdx = colIdx * 26 + (colLetters.charCodeAt(i) - 64);
        }

        return {
            row: rowNum - 1, // 0-based
            col: colIdx - 1  // 0-based
        };
    },

    openMappingModal(calcId) {
        if (!AppState.loadedExcelData) {
            showToast("Lütfen önce bir Excel dosyası bağlayın!", true);
            return;
        }

        const container = document.getElementById('modal-fields-container');
        if (!container) return;
        container.innerHTML = '';

        const fields = this.mappingConfigs[calcId];
        fields.forEach(field => {
            container.insertAdjacentHTML('beforeend', `
                <div class="mapping-row">
                    <span>${field.label}:</span>
                    <input type="text" id="${field.id}" class="form-input mini" value="${field.default}" placeholder="Örn: B3" style="text-align: center;">
                </div>
            `);
        });

        const mappingModal = document.getElementById('mapping-modal');
        if (mappingModal) mappingModal.classList.remove('hidden');
    },

    closeMappingModal() {
        const mappingModal = document.getElementById('mapping-modal');
        if (mappingModal) mappingModal.classList.add('hidden');
    },

    applyMappingData() {
        if (!AppState.loadedExcelData) return;

        const sheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        const fields = this.mappingConfigs[AppState.activeCalc];
        let hasError = false;

        fields.forEach(field => {
            const inputField = document.getElementById(field.id);
            if (!inputField) return;
            const cellCoordStr = inputField.value;
            const coords = this.parseCoordinates(cellCoordStr);

            if (!coords) {
                showToast(`Geçersiz hücre koordinatı: ${cellCoordStr}`, true);
                hasError = true;
                return;
            }

            const rowData = sheet.rows[coords.row];
            const val = rowData ? rowData[coords.col] : null;

            // Strip currency symbols if any, convert to float
            let cleanVal = parseFloat(String(val || 0).replace(/[^\d.,]/g, '').replace(',', '.'));
            if (isNaN(cleanVal)) cleanVal = 0;

            const inputId = field.id.replace('map-', '');
            const inputEl = document.getElementById(inputId);
            if (inputEl) {
                inputEl.value = cleanVal;
            }
        });

        if (!hasError) {
            if (typeof updateActiveCalculatorOutput === 'function') {
                updateActiveCalculatorOutput();
            } else if (typeof IeCalcs !== 'undefined' && IeCalcs.updateActiveOutput) {
                IeCalcs.updateActiveOutput();
            }
            this.closeMappingModal();
            showToast("Veriler bağlanan Excel sayfasından başarıyla okundu!");
        }
    }
};
