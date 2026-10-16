// IE-Excel Pro v2.0 — Data Cleaner Module (data-cleaner.js)
// Handles data trimming, data type conversions, duplicate removals, and empty values formatting

const DataCleaner = {
    cleanedData: null,

    init() {
        const cleanCase = document.getElementById('clean-case');
        const cleanCaseGroup = document.getElementById('clean-case-select-group');
        if (cleanCase && cleanCaseGroup) {
            cleanCase.addEventListener('change', (e) => {
                cleanCaseGroup.classList.toggle('hidden', !e.target.checked);
            });
        }

        const cleanEmpty = document.getElementById('clean-empty');
        const cleanEmptyGroup = document.getElementById('clean-empty-input-group');
        if (cleanEmpty && cleanEmptyGroup) {
            cleanEmpty.addEventListener('change', (e) => {
                cleanEmptyGroup.classList.toggle('hidden', !e.target.checked);
            });
        }

        const cleanBtn = document.getElementById('btn-clean-data');
        if (cleanBtn) {
            cleanBtn.addEventListener('click', () => this.clean());
        }

        const exportBtn = document.getElementById('btn-clean-export');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportCleanedData());
        }

        // Listen for new Excel data loads to reset stats
        AppState.on('excelDataLoaded', () => this.resetPreview());
        AppState.on('excelDataCleared', () => this.resetPreview());
    },

    resetPreview() {
        this.cleanedData = null;
        const exportBtn = document.getElementById('btn-clean-export');
        if (exportBtn) exportBtn.classList.add('hidden');

        const badge = document.getElementById('clean-stats-badge');
        if (badge) badge.textContent = AppState.loadedExcelData ? "Dosya Hazır" : "Excel Yüklenmedi";

        const rowsEl = document.getElementById('clean-stat-rows');
        const emptyEl = document.getElementById('clean-stat-empty');
        if (rowsEl) rowsEl.textContent = "0";
        if (emptyEl) emptyEl.textContent = "0";

        const table = document.getElementById('excel-clean-preview-table');
        if (table) {
            table.querySelector('tbody').innerHTML = `
                <tr>
                    <td colspan="5" style="text-align: center; padding: 2rem; color: var(--text-secondary);">
                        Veri önizlemesini görmek için temizleme işlemini çalıştırın.
                    </td>
                </tr>
            `;
        }
    },

    clean() {
        const lang = AppState.currentLang;
        if (!AppState.loadedExcelData) {
            Toast.error(lang === 'TR' ? "Lütfen önce Excel Bağlantı sekmesinden dosya yükleyin!" : "Please import an Excel file first!");
            return;
        }

        const activeSheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        if (!activeSheet || !activeSheet.rows || activeSheet.rows.length === 0) {
            Toast.error(lang === 'TR' ? "Seçili sayfada veri bulunamadı!" : "No data found in the active sheet!");
            return;
        }

        // Get configurations
        const doTrim = document.getElementById('clean-trim').checked;
        const doNumConvert = document.getElementById('clean-num-convert').checked;
        const doCase = document.getElementById('clean-case').checked;
        const caseMode = document.getElementById('clean-case-mode').value;
        const doDuplicates = document.getElementById('clean-duplicates').checked;
        const doEmpty = document.getElementById('clean-empty').checked;
        const emptyVal = document.getElementById('clean-empty-val').value || "0";

        // Clean matrix
        let originalRows = activeSheet.rows;
        let cleanedRows = [];
        let emptyCount = 0;

        // Process row by row
        for (let r = 0; r < originalRows.length; r++) {
            let row = originalRows[r];
            let newRow = [];

            for (let c = 0; c < row.length; c++) {
                let cellVal = row[c];

                if (cellVal === null || cellVal === undefined || cellVal === '') {
                    emptyCount++;
                    if (doEmpty) {
                        cellVal = isNaN(emptyVal) ? emptyVal : Number(emptyVal);
                    } else {
                        cellVal = '';
                    }
                } else if (typeof cellVal === 'string') {
                    // Trim spaces
                    if (doTrim) {
                        cellVal = cellVal.trim();
                    }

                    // Convert to number
                    if (doNumConvert && cellVal !== '') {
                        // Protect leading zeros (e.g. phone numbers "0532...", material/stock codes "00124")
                        const isLeadingZeroCode = /^0\d+$/.test(cellVal);
                        
                        if (!isLeadingZeroCode) {
                            if (!isNaN(cellVal)) {
                                cellVal = Number(cellVal);
                            } else {
                                // Check Turkish formatted decimal number (e.g. "1.250,50" or "12,50")
                                const trNumMatch = /^-?\d{1,3}(\.\d{3})*(,\d+)?$/.test(cellVal) || /^-?\d+,\d+$/.test(cellVal);
                                if (trNumMatch) {
                                    const normalized = cellVal.replace(/\./g, '').replace(',', '.');
                                    if (!isNaN(normalized)) {
                                        cellVal = Number(normalized);
                                    }
                                }
                            }
                        }
                    }

                    if (doCase && typeof cellVal === 'string') {
                        // Letter casing conversion with full Turkish character support
                        const locale = lang === 'TR' ? 'tr-TR' : 'en-US';
                        if (caseMode === 'upper') {
                            cellVal = cellVal.toLocaleUpperCase(locale);
                        } else if (caseMode === 'lower') {
                            cellVal = cellVal.toLocaleLowerCase(locale);
                        } else if (caseMode === 'proper') {
                            cellVal = cellVal.toLocaleLowerCase(locale).replace(/(?:^|[\s.,\-_/()])[a-zA-ZçğıöşüÇĞİÖŞÜ]/g, (match) => {
                                return match.toLocaleUpperCase(locale);
                            });
                        }
                    }
                }
                newRow.push(cellVal);
            }
            cleanedRows.push(newRow);
        }

        // Remove duplicates if selected
        if (doDuplicates) {
            const seen = new Set();
            cleanedRows = cleanedRows.filter(row => {
                const serialized = JSON.stringify(row);
                if (seen.has(serialized)) {
                    return false;
                }
                seen.add(serialized);
                return true;
            });
        }

        this.cleanedData = cleanedRows;

        // Update statistics
        const rowsEl = document.getElementById('clean-stat-rows');
        const emptyEl = document.getElementById('clean-stat-empty');
        if (rowsEl) rowsEl.textContent = cleanedRows.length;
        if (emptyEl) emptyEl.textContent = emptyCount;

        const badge = document.getElementById('clean-stats-badge');
        if (badge) badge.textContent = lang === 'TR' ? "Temizlendi" : "Cleaned";

        // Render preview table
        this.renderPreviewTable(cleanedRows);

        // Show download button
        const exportBtn = document.getElementById('btn-clean-export');
        if (exportBtn) exportBtn.classList.remove('hidden');

        Toast.success(lang === 'TR' ? "Veri temizleme operasyonları başarıyla tamamlandı!" : "Data cleaning operations completed successfully!");
    },

    escapeHtml(str) {
        if (str === null || str === undefined) return '';
        return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#039;');
    },

    renderPreviewTable(rows) {
        const table = document.getElementById('excel-clean-preview-table');
        if (!table) return;

        // Limit preview to first 10 rows and 10 columns for UI speed
        const previewRows = rows.slice(0, 10);
        const headerCols = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'];

        let html = `<thead><tr><th style="width: 50px;"></th>`;
        const colCount = previewRows[0] ? Math.min(10, previewRows[0].length) : 4;
        
        for (let i = 0; i < colCount; i++) {
            html += `<th>${headerCols[i] || 'Col'}</th>`;
        }
        html += `</tr></thead><tbody>`;

        previewRows.forEach((row, idx) => {
            html += `<tr><td class="col-idx" style="background-color: rgba(255,255,255,0.02); font-weight: 600; text-align: center;">${idx + 1}</td>`;
            for (let c = 0; c < colCount; c++) {
                const safeVal = this.escapeHtml(row[c] !== undefined ? row[c] : '');
                html += `<td>${safeVal}</td>`;
            }
            html += `</tr>`;
        });

        if (rows.length > 10) {
            html += `<tr><td colspan="${colCount + 1}" style="text-align: center; font-size: 0.75rem; color: var(--text-secondary); background-color: rgba(0,0,0,0.1);">... ve ${rows.length - 10} satır daha</td></tr>`;
        }

        html += `</tbody>`;
        table.innerHTML = html;
    },

    async exportCleanedData() {
        const lang = AppState.currentLang;
        if (!this.cleanedData) return;

        if (!window.electronAPI) {
            Toast.error(I18n.getText('toastDesktopOnly', lang));
            return;
        }

        try {
            const defaultName = "temizlenmis_veri.xlsx";
            const filePath = await window.electronAPI.saveFile(defaultName);
            if (!filePath) return; // User canceled

            Toast.info(lang === 'TR' ? "Excel dosyası oluşturuluyor..." : "Generating Excel file...");
            const response = await window.electronAPI.writeFile(
                filePath,
                "Temiz Veri",
                this.cleanedData,
                lang
            );

            if (response && response.success) {
                Toast.success(I18n.getText('toastDownloaded', lang));
            } else {
                Toast.error((lang === 'TR' ? "Dosya kaydetme hatası: " : "File save error: ") + response.error);
            }
        } catch (error) {
            Toast.error((lang === 'TR' ? "Hata: " : "Error: ") + error.message);
        }
    }
};

window.DataCleaner = DataCleaner;
