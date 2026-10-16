// IE-Excel Pro v2.0 — DÜŞEYARA & ÇAPRAZARA Sihirbazı Modülü
const VLookup = {
    init() {
        const subTabs = document.querySelectorAll('.tab-sub-btn');
        subTabs.forEach(tab => {
            tab.addEventListener('click', (e) => {
                subTabs.forEach(btn => btn.classList.remove('active'));
                tab.classList.add('active');
                
                const type = tab.getAttribute('data-lookup-type');
                AppState.currentLookupType = type;

                const vlInputs = document.getElementById('vlookup-inputs');
                const xlInputs = document.getElementById('xlookup-inputs');
                if (type === 'vlookup') {
                    if (vlInputs) vlInputs.classList.remove('hidden');
                    if (xlInputs) xlInputs.classList.add('hidden');
                } else {
                    if (vlInputs) vlInputs.classList.add('hidden');
                    if (xlInputs) xlInputs.classList.remove('hidden');
                }
                this.updateFormula();
            });
        });

        // Handle lookup source select
        const srcSelect = document.getElementById('lookup-source-select');
        if (srcSelect) {
            srcSelect.addEventListener('change', (e) => {
                const val = e.target.value;
                if (val === 'loaded' && !AppState.loadedExcelData) {
                    showToast("Öncelikle Excel Bağlantısı tablosundan bir dosya yüklemelisiniz!", true);
                    srcSelect.value = 'static';
                    return;
                }

                AppState.lookupSource = val;
                this.configureLookupUI();
                this.updateFormula();
            });
        }

        // Inputs listener
        const inputs = ['vl-lookup-val', 'vl-col-idx', 'vl-range', 'xl-lookup-val', 'xl-return-array', 'vl-lookup-val-text', 'vl-col-idx-num', 'xl-lookup-val-text'];
        inputs.forEach(id => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('input', () => this.updateFormula());
                el.addEventListener('change', () => this.updateFormula());
            }
        });

        const runBtn = document.getElementById('btn-run-lookup');
        if (runBtn) {
            runBtn.addEventListener('click', () => {
                this.runAnimation();
            });
        }

        this.updateFormula();
    },

    configureLookupUI() {
        const isLoaded = (AppState.lookupSource === 'loaded');
        
        const vlVal = document.getElementById('vl-lookup-val');
        const vlValTxt = document.getElementById('vl-lookup-val-text');
        const vlColIdx = document.getElementById('vl-col-idx');
        const vlColIdxNum = document.getElementById('vl-col-idx-num');
        const vlColDesc = document.getElementById('vl-col-idx-desc');

        const xlVal = document.getElementById('xl-lookup-val');
        const xlValTxt = document.getElementById('xl-lookup-val-text');

        if (vlVal) vlVal.classList.toggle('hidden', isLoaded);
        if (vlValTxt) vlValTxt.classList.toggle('hidden', !isLoaded);
        if (vlColIdx) vlColIdx.classList.toggle('hidden', isLoaded);
        if (vlColIdxNum) vlColIdxNum.classList.toggle('hidden', !isLoaded);
        if (vlColDesc) vlColDesc.classList.toggle('hidden', isLoaded);

        if (xlVal) xlVal.classList.toggle('hidden', isLoaded);
        if (xlValTxt) xlValTxt.classList.toggle('hidden', !isLoaded);

        if (isLoaded) {
            const sheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
            const lastRow = sheet.rows.length;
            const vlTableArr = document.getElementById('vl-table-array');
            if (vlTableArr) vlTableArr.value = `A2:D${lastRow}`;
            const xlLookupArr = document.getElementById('xl-lookup-array');
            if (xlLookupArr) xlLookupArr.value = `A2:A${lastRow}`;
            
            const returnSelect = document.getElementById('xl-return-array');
            if (returnSelect) {
                returnSelect.innerHTML = `
                    <option value="B2:B${lastRow}" selected>B2:B${lastRow} (B Sütunu)</option>
                    <option value="C2:C${lastRow}">C2:C${lastRow} (C Sütunu)</option>
                    <option value="D2:D${lastRow}">D2:D${lastRow} (D Sütunu)</option>
                `;
            }
            
            this.renderExcelToGrid(sheet);
        } else {
            const vlTableArr = document.getElementById('vl-table-array');
            if (vlTableArr) vlTableArr.value = "A2:D5";
            const xlLookupArr = document.getElementById('xl-lookup-array');
            if (xlLookupArr) xlLookupArr.value = "A2:A5";
            
            const returnSelect = document.getElementById('xl-return-array');
            if (returnSelect) {
                returnSelect.innerHTML = `
                    <option value="B2:B5">B2:B5 (Ürün Adı)</option>
                    <option value="C2:C5" selected>C2:C5 (Birim Fiyat)</option>
                    <option value="D2:D5">D2:D5 (Stok Miktarı)</option>
                `;
            }
            
            this.restoreStaticGrid();
        }
    },

    renderExcelToGrid(sheet) {
        const table = document.getElementById('lookup-grid');
        if (!table) return;
        table.innerHTML = '';

        const headerRow = document.createElement('tr');
        headerRow.innerHTML = `<th></th><th>A</th><th>B</th><th>C</th><th>D</th>`;
        table.appendChild(headerRow);

        const rowCount = Math.min(7, sheet.rows.length);
        for (let r = 0; r < rowCount; r++) {
            const rowData = sheet.rows[r];
            const tr = document.createElement('tr');
            tr.setAttribute('data-row', r + 1);
            tr.id = `lookup-row-${r + 1}`;

            let thCell = `<th>${r + 1}</th>`;
            let tdCells = '';
            for (let c = 0; c < 4; c++) {
                const val = rowData[c] !== undefined ? rowData[c] : '';
                tdCells += `<td data-col="${c + 1}">${val}</td>`;
            }
            tr.innerHTML = thCell + tdCells;
            table.appendChild(tr);
        }
    },

    restoreStaticGrid() {
        const table = document.getElementById('lookup-grid');
        if (!table) return;
        table.innerHTML = `
            <thead>
                <tr>
                    <th></th>
                    <th>A (Kod)</th>
                    <th>B (Ürün Adı)</th>
                    <th>C (Fiyat)</th>
                    <th>D (Stok)</th>
                </tr>
            </thead>
            <tbody>
                <tr data-row="1">
                    <th>1</th>
                    <td class="header-col">Ürün Kodu</td>
                    <td class="header-col">Ürün Adı</td>
                    <td class="header-col">Birim Fiyat</td>
                    <td class="header-col">Stok</td>
                </tr>
                <tr data-row="2" id="lookup-row-2">
                    <th>2</th>
                    <td data-col="1">U-101</td>
                    <td data-col="2">Civata</td>
                    <td data-col="3">5 TL</td>
                    <td data-col="4">1500</td>
                </tr>
                <tr data-row="3" id="lookup-row-3">
                    <th>3</th>
                    <td data-col="1">Somun</td>
                    <td data-col="2">Somun</td>
                    <td data-col="3">3 TL</td>
                    <td data-col="4">2500</td>
                </tr>
                <tr data-row="4" id="lookup-row-4">
                    <th>4</th>
                    <td data-col="1">U-103</td>
                    <td data-col="2">Rulman</td>
                    <td data-col="3">45 TL</td>
                    <td data-col="4">300</td>
                </tr>
                <tr data-row="5" id="lookup-row-5">
                    <th>5</th>
                    <td data-col="1">U-104</td>
                    <td data-col="2">Dişli</td>
                    <td data-col="3">120 TL</td>
                    <td data-col="4">80</td>
                </tr>
            </tbody>
        `;
    },

    updateFormula() {
        let formula = '';
        const sep = AppState.currentSeparator;
        const isLoaded = (AppState.lookupSource === 'loaded');

        const formulaLang = AppState.currentLang;

        if (AppState.currentLookupType === 'vlookup') {
            const valEl = isLoaded ? document.getElementById('vl-lookup-val-text') : document.getElementById('vl-lookup-val');
            const colEl = isLoaded ? document.getElementById('vl-col-idx-num') : document.getElementById('vl-col-idx');
            const rangeEl = document.getElementById('vl-range');

            const val = valEl ? valEl.value : '';
            const col = colEl ? colEl.value : '';
            const range = rangeEl ? rangeEl.value : 'YANLIŞ';
            
            const fName = formulaLang === 'TR' ? 'DÜŞEYARA' : 'VLOOKUP';
            const rangeText = range === 'YANLIŞ' ? (formulaLang === 'TR' ? 'YANLIŞ' : 'FALSE') : (formulaLang === 'TR' ? 'DOĞRU' : 'TRUE');
            
            const tableArrEl = document.getElementById('vl-table-array');
            const tableArr = tableArrEl ? tableArrEl.value : 'A2:D5';
            formula = `=${fName}("${val}"${sep} ${tableArr}${sep} ${col}${sep} ${rangeText})`;
        } else {
            const valEl = isLoaded ? document.getElementById('xl-lookup-val-text') : document.getElementById('xl-lookup-val');
            const retEl = document.getElementById('xl-return-array');
            const lookupArrEl = document.getElementById('xl-lookup-array');

            const val = valEl ? valEl.value : '';
            const ret = retEl ? retEl.value : '';
            const lookupArr = lookupArrEl ? lookupArrEl.value : '';
            
            const fName = formulaLang === 'TR' ? 'ÇAPRAZARA' : 'XLOOKUP';
            formula = `=${fName}("${val}"${sep} ${lookupArr}${sep} ${ret})`;
        }

        const formulaTextEl = document.getElementById('lookup-formula-text');
        if (formulaTextEl) formulaTextEl.textContent = formula;
    },

    async runAnimation() {
        const btn = document.getElementById('btn-run-lookup');
        if (!btn) return;
        btn.disabled = true;
        btn.textContent = "Aranıyor...";

        // Reset styles
        document.querySelectorAll('#lookup-grid td').forEach(td => {
            td.classList.remove('cell-scanning', 'cell-matched');
        });
        document.querySelectorAll('#lookup-grid tr').forEach(tr => {
            tr.classList.remove('row-scanning', 'row-matched');
        });

        const isLoaded = (AppState.lookupSource === 'loaded');
        
        let val = '';
        if (isLoaded) {
            const el = (AppState.currentLookupType === 'vlookup' ? document.getElementById('vl-lookup-val-text') : document.getElementById('xl-lookup-val-text'));
            val = el ? el.value : '';
        } else {
            const el = (AppState.currentLookupType === 'vlookup' ? document.getElementById('vl-lookup-val') : document.getElementById('xl-lookup-val'));
            val = el ? el.value : '';
        }

        const explanationEl = document.getElementById('lookup-explanation');
        const resultValEl = document.getElementById('lookup-result-val');
        if (resultValEl) resultValEl.textContent = "...";

        // Read rows mapping
        let rows = [];
        if (isLoaded) {
            const sheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
            const rowCount = Math.min(7, sheet.rows.length);
            for (let r = 1; r < rowCount; r++) {
                const rowData = sheet.rows[r];
                rows.push({
                    id: `lookup-row-${r + 1}`,
                    key: String(rowData[0] || '').trim(),
                    name: String(rowData[1] || ''),
                    price: String(rowData[2] || ''),
                    stock: String(rowData[3] || '')
                });
            }
        } else {
            rows = [
                { id: 'lookup-row-2', key: 'U-101', name: 'Civata', price: '5 TL', stock: '1500' },
                { id: 'lookup-row-3', key: 'U-102', name: 'Somun', price: '3 TL', stock: '2500' },
                { id: 'lookup-row-4', key: 'U-103', name: 'Rulman', price: '45 TL', stock: '300' },
                { id: 'lookup-row-5', key: 'U-104', name: 'Dişli', price: '120 TL', stock: '80' }
            ];
        }

        let matchedRowObj = null;
        
        // Scan rows
        for (let i = 0; i < rows.length; i++) {
            const rowObj = rows[i];
            const rowEl = document.getElementById(rowObj.id);
            if (!rowEl) continue;
            const cellCodeEl = rowEl.cells[1]; // Column A is the 2nd cell in HTML tr (1st is the th)

            rowEl.classList.add('row-scanning');
            if (cellCodeEl) cellCodeEl.classList.add('cell-scanning');
            
            if (explanationEl) {
                explanationEl.innerHTML = `<strong>Arama Yapılıyor:</strong> Birinci sütunda <code>"${val}"</code> değeri aranıyor. <br>Şu an <strong>${rowObj.key}</strong> hücresi kontrol ediliyor...`;
            }
            
            await new Promise(resolve => setTimeout(resolve, 800));

            if (rowObj.key.toLowerCase() === val.toLowerCase()) {
                rowEl.classList.remove('row-scanning');
                rowEl.classList.add('row-matched');
                if (cellCodeEl) {
                    cellCodeEl.classList.remove('cell-scanning');
                    cellCodeEl.classList.add('cell-matched');
                }
                matchedRowObj = rowObj;
                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>DEĞER BULUNDU!</strong> <code>"${val}"</code> anahtarı bulundu! Satır kilitlendi. Sonuç sütunu aranıyor...`;
                }
                await new Promise(resolve => setTimeout(resolve, 800));
                break;
            } else {
                rowEl.classList.remove('row-scanning');
                if (cellCodeEl) cellCodeEl.classList.remove('cell-scanning');
            }
        }

        if (matchedRowObj) {
            const matchedRowEl = document.getElementById(matchedRowObj.id);
            
            if (AppState.currentLookupType === 'vlookup') {
                const colIdxValEl = isLoaded ? document.getElementById('vl-col-idx-num') : document.getElementById('vl-col-idx');
                const colIdx = colIdxValEl ? parseInt(colIdxValEl.value) : 2;
                
                if (colIdx > 0 && colIdx < matchedRowEl.cells.length) {
                    const targetCell = matchedRowEl.cells[colIdx];
                    targetCell.classList.add('cell-matched');

                    let resultVal = targetCell.textContent;
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>Veri Getirildi:</strong> Kilitlenen satırdaki ${colIdx}. sütun hücresindeki değer başarıyla döndürüldü: <strong>${resultVal}</strong>.`;
                    }
                    if (resultValEl) resultValEl.textContent = resultVal;
                } else {
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>HATA!</strong> Sütun İndis Sayısı (${colIdx}) tablonun sütun sayısını aşıyor.`;
                    }
                    if (resultValEl) resultValEl.textContent = "#REF!";
                }
            } else {
                // XLOOKUP
                const retColValEl = document.getElementById('xl-return-array');
                const retColVal = retColValEl ? retColValEl.value : 'B2:B5';
                let targetCellIdx = 2; // B
                
                if (retColVal.includes('C')) { targetCellIdx = 3; }
                if (retColVal.includes('D')) { targetCellIdx = 4; }

                const targetCell = matchedRowEl.cells[targetCellIdx];
                if (targetCell) {
                    targetCell.classList.add('cell-matched');
                    let resultVal = targetCell.textContent;
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>Veri Getirildi (ÇAPRAZARA):</strong> Döndürülen dizi olan <code>${retColVal}</code> sütunundan eşleşen değer çekildi: <strong>${resultVal}</strong>.`;
                    }
                    if (resultValEl) resultValEl.textContent = resultVal;
                }
            }
        } else {
            if (explanationEl) {
                explanationEl.innerHTML = `<strong>HATA!</strong> Değer tabloda bulunamadı. Formül <strong>#YOK (#N/A)</strong> hatası verecektir.`;
            }
            if (resultValEl) resultValEl.textContent = "#YOK";
        }

        btn.disabled = false;
        btn.textContent = "Simüle Et & Görselleştir";
    }
};
