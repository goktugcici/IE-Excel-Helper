const { dialog, shell, app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const Store = require('electron-store');
const templateGenerator = require('./templates');
const Logger = require('./logger');
const LicenseManager = require('./license-manager');
const ExcelExportService = require('./excel-export-service');

// Initialize electron-store
const store = new Store();
const licenseManager = new LicenseManager(store);

// File Watcher State (Canlı Dosya İzleme)
let currentWatcher = null;
let lastWatchedPath = null;
let lastMtime = 0;
let debounceTimer = null;

function registerIpcHandlers(ipcMain, windowProvider) {
    const getWin = () => (typeof windowProvider === 'function' ? windowProvider() : windowProvider) || BrowserWindow.getFocusedWindow();
    // shell handlers
    ipcMain.handle('shell:openExternal', async (event, url) => {
        try {
            const parsed = new URL(String(url));
            if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
                return { success: false, error: 'Unsupported URL protocol' };
            }
            await shell.openExternal(parsed.toString());
            return { success: true };
        } catch (e) {
            Logger.error('openExternal error', e);
            return { success: false, error: e.message };
        }
    });

    ipcMain.handle('shell:showItemInFolder', async (event, fullPath) => {
        try {
            shell.showItemInFolder(fullPath);
            return { success: true };
        } catch (e) {
            return { success: false, error: e.message };
        }
    });

    // App info handler
    ipcMain.handle('app:getVersion', () => {
        return app.getVersion();
    });

    // electron-store handlers
    ipcMain.handle('store:get', (event, key) => {
        return store.get(key);
    });

    ipcMain.handle('store:set', (event, key, val) => {
        store.set(key, val);
        return true;
    });

    // Open File Dialog
    ipcMain.handle('dialog:openFile', async () => {
        const { canceled, filePaths } = await dialog.showOpenDialog(getWin(), {
            title: 'Excel Dosyası Seçin',
            filters: [
                { name: 'Excel Dosyaları', extensions: ['xlsx', 'xls', 'csv'] }
            ],
            properties: ['openFile']
        });

        if (canceled) {
            return null;
        } else {
            return filePaths[0];
        }
    });

    // Select Directory Dialog
    ipcMain.handle('dialog:selectDirectory', async () => {
        const { canceled, filePaths } = await dialog.showOpenDialog(getWin(), {
            title: 'Şablonların Kaydedileceği Klasörü Seçin',
            properties: ['openDirectory']
        });

        if (canceled) {
            return null;
        } else {
            return filePaths[0];
        }
    });

    // Save File Dialog
    ipcMain.handle('dialog:saveFile', async (event, defaultName) => {
        const { canceled, filePath } = await dialog.showSaveDialog(getWin(), {
            title: 'Excel Olarak Kaydet',
            defaultPath: defaultName, // default name or full path can be supplied
            filters: [
                { name: 'Excel Çalışma Kitabı', extensions: ['xlsx'] }
            ]
        });

        if (canceled) {
            return null;
        } else {
            return filePath;
        }
    });

    // Show Save Dialog with full options support
    ipcMain.handle('dialog:showSaveDialog', async (event, options = {}) => {
        return await dialog.showSaveDialog(getWin(), {
            title: options.title || 'Excel Olarak Kaydet',
            defaultPath: options.defaultPath,
            filters: options.filters || [{ name: 'Excel Çalışma Kitabı', extensions: ['xlsx'] }]
        });
    });

    // Read Excel File
    ipcMain.handle('excel:readFile', async (event, filePath) => {
        try {
            const workbook = new ExcelJS.Workbook();
            
            // Handle CSV vs XLSX
            if (filePath.endsWith('.csv')) {
                await workbook.csv.readFile(filePath);
            } else {
                await workbook.xlsx.readFile(filePath);
            }

            const result = {
                fileName: path.basename(filePath),
                filePath: filePath,
                sheets: []
            };

            workbook.eachSheet((worksheet, sheetId) => {
                const sheetData = {
                    name: worksheet.name,
                    rows: []
                };

                // Read up to 100 rows and 20 columns for preview
                const rowCount = Math.min(100, worksheet.rowCount);
                
                for (let r = 1; r <= rowCount; r++) {
                    const row = worksheet.getRow(r);
                    const rowValues = [];
                    // Read up to 20 columns
                    for (let c = 1; c <= 20; c++) {
                        const cell = row.getCell(c);
                        let val = cell.value;
                        
                        // Format formulas if any
                        if (val && typeof val === 'object' && val.formula) {
                            val = '=' + val.formula; // Represent as text formula
                        } else if (val instanceof Date) {
                            val = val.toLocaleDateString();
                        } else if (val === null || val === undefined) {
                            val = '';
                        } else if (typeof val === 'object' && val.result !== undefined) {
                            val = val.result; // Just show evaluation result if formulas are pre-evaluated
                        }
                        rowValues.push(val);
                    }
                    sheetData.rows.push(rowValues);
                }
                result.sheets.push(sheetData);
            });

            return { success: true, data: result };
        } catch (error) {
            Logger.error("Excel okuma hatası", error);
            return { success: false, error: error.message };
        }
    });

    // Write Excel File
    ipcMain.handle('excel:writeFile', async (event, { filePath, sheetName, dataMatrix, lang }) => {
        try {
            const workbook = new ExcelJS.Workbook();
            const worksheet = workbook.addWorksheet(sheetName);

            // Styling tokens
            const headerFont = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
            const normalFont = { name: 'Segoe UI', size: 10 };
            const formulaFont = { name: 'Consolas', size: 10, color: { argb: 'FF0066CC' } };
            
            const headerFill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF107C41' } // Excel Green
            };
            const titleFill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF1E293B' } // Slate Dark Title
            };
            const subHeaderFill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFECEFF1' } // Light Grey Sub-Header
            };

            const thinBorder = {
                top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
                left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
                bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
                right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
            };

            // Write grid cells
            dataMatrix.forEach((row, rowIdx) => {
                const excelRowIdx = rowIdx + 1;
                const excelRow = worksheet.getRow(excelRowIdx);

                row.forEach((val, colIdx) => {
                    const excelColIdx = colIdx + 1;
                    const cell = excelRow.getCell(excelColIdx);

                    if (typeof val === 'string' && val.startsWith('=')) {
                        // Set cell as formula. Remove leading '='
                        const cleanFormula = val.substring(1);
                        cell.value = { formula: cleanFormula };
                        cell.font = formulaFont;
                    } else {
                        cell.value = val;
                        cell.font = normalFont;
                    }

                    cell.border = thinBorder;

                    // Auto-styling based on row and cell contents
                    if (rowIdx === 0) {
                        // Title Row
                        cell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
                        cell.fill = titleFill;
                    } else if (val === "Parametre" || val === "KPI" || val === "KPI Göstergeleri" || val === "Hesaplama Sonuçları" || val === "Tahmin Sonuçları" || val === "PERT Hesaplama Çıktıları" || val === "Performans Ölçütleri") {
                        // Column header / Section separator
                        cell.font = headerFont;
                        cell.fill = headerFill;
                    } else if (rowIdx === 1 || val === "Dönem" || val === "Süre Türü") {
                        // Column headings
                        cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FF1F2937' } };
                        cell.fill = subHeaderFill;
                    }

                    // Alignment
                    if (colIdx === 1 && typeof val === 'number') {
                        cell.alignment = { horizontal: 'right' };
                    } else if (colIdx === 0) {
                        cell.alignment = { horizontal: 'left' };
                    } else {
                        cell.alignment = { horizontal: 'center' };
                    }
                });
            });

            // Sütun genişliklerini dinamik belirle (kilitli 3 sütun yerine otomatik uyum)
            const maxCols = dataMatrix.reduce((max, r) => Math.max(max, Array.isArray(r) ? r.length : 0), 0);
            const dynamicColumns = [];
            for (let c = 0; c < maxCols; c++) {
                let maxLen = 14;
                for (let r = 0; r < Math.min(60, dataMatrix.length); r++) {
                    const cellVal = dataMatrix[r] ? dataMatrix[r][c] : '';
                    if (cellVal !== undefined && cellVal !== null) {
                        const strLen = String(cellVal).length;
                        if (strLen > maxLen) maxLen = strLen;
                    }
                }
                dynamicColumns.push({ width: Math.min(55, Math.max(14, maxLen + 3)) });
            }
            worksheet.columns = dynamicColumns;

            await workbook.xlsx.writeFile(filePath);
            return { success: true };
        } catch (error) {
            Logger.error("Excel yazma hatası", error);
            return { success: false, error: error.message };
        }
    });

    // Specialized Excel Reports (AHP, VSM, Kaizen A3, Carbon Footprint, Acceptance Sampling)
    ipcMain.handle('excel:exportSpecializedReport', async (event, { reportType, filePath, data, lang }) => {
        try {
            return await ExcelExportService.exportReport(reportType, filePath, data, lang);
        } catch (error) {
            Logger.error('Özel Excel raporu dışa aktarma hatası', error);
            return { success: false, error: error.message };
        }
    });

    // Generate Template
    ipcMain.handle('excel:generateTemplate', async (event, { templateKey, filePath }) => {
        try {
            await templateGenerator.generateTemplate(templateKey, filePath);
            return { success: true };
        } catch (error) {
            Logger.error("Şablon oluşturma hatası", error);
            return { success: false, error: error.message };
        }
    });

    // === License Handlers (Lisans Yönetimi) ===
    ipcMain.handle('license:getStatus', async () => {
        try {
            return licenseManager.getStatus();
        } catch (error) {
            Logger.error('Lisans durum sorgulama hatası', error);
            return { isPremium: false, key: null };
        }
    });

    ipcMain.handle('license:activate', async (event, key) => {
        try {
            return await licenseManager.activate(key);
        } catch (error) {
            Logger.error('Lisans aktivasyon hatası', error);
            return { success: false, message: error.message };
        }
    });

    ipcMain.handle('license:deactivate', async () => {
        try {
            return await licenseManager.deactivate();
        } catch (error) {
            Logger.error('Lisans deaktivasyon hatası', error);
            return { success: false, message: error.message };
        }
    });

    ipcMain.handle('license:periodicCheck', async () => {
        try {
            return await licenseManager.periodicCheck();
        } catch (error) {
            Logger.error('Periyodik lisans kontrol hatası', error);
            return { isPremium: false, key: null };
        }
    });

    // === File Watcher Handlers (Canlı Dosya İzleme) ===
    const stopWatcherInternal = () => {
        if (debounceTimer) {
            clearTimeout(debounceTimer);
            debounceTimer = null;
        }
        if (currentWatcher) {
            try { currentWatcher.close(); } catch (e) {}
            currentWatcher = null;
        }
        lastWatchedPath = null;
    };

    ipcMain.handle('file:startWatch', async (event, targetPath) => {
        stopWatcherInternal();
        if (!targetPath || !fs.existsSync(targetPath)) {
            return { success: false, error: 'Dosya bulunamadı' };
        }

        try {
            const stat = fs.statSync(targetPath);
            lastMtime = stat.mtimeMs;
            lastWatchedPath = targetPath;
            const dir = path.dirname(targetPath);
            const targetBase = path.basename(targetPath).toLowerCase();

            currentWatcher = fs.watch(dir, (eventType, filename) => {
                if (!filename) return;
                if (filename.toLowerCase() === targetBase) {
                    if (debounceTimer) clearTimeout(debounceTimer);
                    debounceTimer = setTimeout(() => {
                        try {
                            if (!fs.existsSync(targetPath)) return;
                            const newStat = fs.statSync(targetPath);
                            if (newStat.mtimeMs > lastMtime) {
                                lastMtime = newStat.mtimeMs;
                                const win = getWin();
                                if (win && !win.isDestroyed()) {
                                    win.webContents.send('file:changed', targetPath);
                                }
                            }
                        } catch (err) {
                            // Excel may briefly hold a write lock; retry once after 400ms
                            setTimeout(() => {
                                try {
                                    if (fs.existsSync(targetPath)) {
                                        const retryStat = fs.statSync(targetPath);
                                        if (retryStat.mtimeMs > lastMtime) {
                                            lastMtime = retryStat.mtimeMs;
                                            const win = getWin();
                                            if (win && !win.isDestroyed()) {
                                                win.webContents.send('file:changed', targetPath);
                                            }
                                        }
                                    }
                                } catch (e) {}
                            }, 400);
                        }
                    }, 500);
                }
            });

            return { success: true };
        } catch (error) {
            Logger.error('Dosya izleyici hatası', error);
            return { success: false, error: error.message };
        }
    });

    ipcMain.handle('file:stopWatch', async () => {
        stopWatcherInternal();
        return { success: true };
    });
}

module.exports = { registerIpcHandlers };
