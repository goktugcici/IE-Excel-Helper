// IE-Excel Pro v2.0 — Gelişmiş Arama & Hesaplama Modülü
const AdvancedLookup = {
    init() {
        const subTabs = document.querySelectorAll('#adv-lookup-tabs .tab-sub-btn');
        subTabs.forEach(tab => {
            tab.addEventListener('click', (e) => {
                subTabs.forEach(btn => btn.classList.remove('active'));
                tab.classList.add('active');
                
                const type = tab.getAttribute('data-adv-type');
                AppState.currentAdvType = type;

                // Hide all inputs
                const imInputs = document.getElementById('adv-index-match-inputs');
                const sumInputs = document.getElementById('adv-sumifs-inputs');
                const countInputs = document.getElementById('adv-countifs-inputs');
                const gridTitle = document.getElementById('adv-lookup-grid-title');

                if (imInputs) imInputs.classList.add('hidden');
                if (sumInputs) sumInputs.classList.add('hidden');
                if (countInputs) countInputs.classList.add('hidden');

                if (type === 'index-match') {
                    if (imInputs) imInputs.classList.remove('hidden');
                    if (gridTitle) gridTitle.textContent = "Görsel Arama Süreci (İNDİS & KAÇINCI)";
                } else if (type === 'sumifs') {
                    if (sumInputs) sumInputs.classList.remove('hidden');
                    if (gridTitle) gridTitle.textContent = "Görsel Toplama Süreci (ÇOKETOPLA)";
                } else if (type === 'countifs') {
                    if (countInputs) countInputs.classList.remove('hidden');
                    if (gridTitle) gridTitle.textContent = "Görsel Sayma Süreci (ÇOKEĞERSAY)";
                }

                this.renderGrid();
                this.updateFormula();
                
                // Reset result and explanation
                const resultEl = document.getElementById('adv-lookup-result-val');
                if (resultEl) resultEl.textContent = "-";
                const expEl = document.getElementById('adv-lookup-explanation');
                if (expEl) expEl.innerHTML = "<strong>Adımlar:</strong> Simüle Et butonuna tıklayarak formülün hücreleri nasıl taradığını ve hesaplama yaptığını animasyonlu olarak görebilirsiniz.";
            });
        });

        // Inputs listeners
        const imInputs = ['adv-im-lookup-val', 'adv-im-return-col'];
        const sumInputs = ['adv-sum-col', 'adv-sum-criteria1-val', 'adv-sum-criteria2-val'];
        const countInputs = ['adv-count-criteria1-val', 'adv-count-criteria2-val'];

        [...imInputs, ...sumInputs, ...countInputs].forEach(id => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('change', () => this.updateFormula());
                el.addEventListener('input', () => this.updateFormula());
            }
        });

        const runBtn = document.getElementById('btn-run-adv-lookup');
        if (runBtn) {
            runBtn.addEventListener('click', () => {
                this.runAnimation();
            });
        }

        this.renderGrid();
        this.updateFormula();
    },

    renderGrid() {
        const table = document.getElementById('adv-lookup-grid');
        if (!table) return;
        table.innerHTML = '';

        if (AppState.currentAdvType === 'index-match') {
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
                    <tr data-row="2" id="adv-row-2">
                        <th>2</th>
                        <td data-col="1">U-101</td>
                        <td data-col="2">Civata</td>
                        <td data-col="3">5 TL</td>
                        <td data-col="4">1500</td>
                    </tr>
                    <tr data-row="3" id="adv-row-3">
                        <th>3</th>
                        <td data-col="1">U-102</td>
                        <td data-col="2">Somun</td>
                        <td data-col="3">3 TL</td>
                        <td data-col="4">2500</td>
                    </tr>
                    <tr data-row="4" id="adv-row-4">
                        <th>4</th>
                        <td data-col="1">U-103</td>
                        <td data-col="2">Rulman</td>
                        <td data-col="3">45 TL</td>
                        <td data-col="4">300</td>
                    </tr>
                    <tr data-row="5" id="adv-row-5">
                        <th>5</th>
                        <td data-col="1">U-104</td>
                        <td data-col="2">Dişli</td>
                        <td data-col="3">120 TL</td>
                        <td data-col="4">80</td>
                    </tr>
                </tbody>
            `;
        } else {
            table.innerHTML = `
                <thead>
                    <tr>
                        <th></th>
                        <th>A (Makine)</th>
                        <th>B (Vardiya)</th>
                        <th>C (Miktar)</th>
                        <th>D (Iskarta)</th>
                    </tr>
                </thead>
                <tbody>
                    <tr data-row="1">
                        <th>1</th>
                        <td class="header-col">Makine</td>
                        <td class="header-col">Vardiya</td>
                        <td class="header-col">Üretim Miktarı</td>
                        <td class="header-col">Iskarta Adedi</td>
                    </tr>
                    <tr data-row="2" id="adv-row-2">
                        <th>2</th>
                        <td data-col="1">CNC-1</td>
                        <td data-col="2">Gündüz</td>
                        <td data-col="3">150</td>
                        <td data-col="4">5</td>
                    </tr>
                    <tr data-row="3" id="adv-row-3">
                        <th>3</th>
                        <td data-col="1">CNC-2</td>
                        <td data-col="2">Gece</td>
                        <td data-col="3">120</td>
                        <td data-col="4">8</td>
                    </tr>
                    <tr data-row="4" id="adv-row-4">
                        <th>4</th>
                        <td data-col="1">CNC-1</td>
                        <td data-col="2">Gece</td>
                        <td data-col="3">180</td>
                        <td data-col="4">12</td>
                    </tr>
                    <tr data-row="5" id="adv-row-5">
                        <th>5</th>
                        <td data-col="1">Montaj</td>
                        <td data-col="2">Gündüz</td>
                        <td data-col="3">200</td>
                        <td data-col="4">2</td>
                    </tr>
                    <tr data-row="6" id="adv-row-6">
                        <th>6</th>
                        <td data-col="1">CNC-2</td>
                        <td data-col="2">Gündüz</td>
                        <td data-col="3">140</td>
                        <td data-col="4">4</td>
                    </tr>
                </tbody>
            `;
        }
    },

    updateFormula() {
        let formula = '';
        const sep = AppState.currentSeparator;
        const formulaLang = AppState.currentLang;
        const formulaTextEl = document.getElementById('adv-lookup-formula-text');
        if (!formulaTextEl) return;

        if (AppState.currentAdvType === 'index-match') {
            const valEl = document.getElementById('adv-im-lookup-val');
            const retEl = document.getElementById('adv-im-return-col');
            const lookupColEl = document.getElementById('adv-im-lookup-col');

            const val = valEl ? valEl.value : '';
            const ret = retEl ? retEl.value : '';
            const lookupCol = lookupColEl ? lookupColEl.value : '';

            const indexName = formulaLang === 'TR' ? 'İNDİS' : 'INDEX';
            const matchName = formulaLang === 'TR' ? 'KAÇINCI' : 'MATCH';

            formula = `=${indexName}(${ret}${sep} ${matchName}("${val}"${sep} ${lookupCol}${sep} 0))`;
        } else if (AppState.currentAdvType === 'sumifs') {
            const sumColEl = document.getElementById('adv-sum-col');
            const crit1ValEl = document.getElementById('adv-sum-criteria1-val');
            const crit2ValEl = document.getElementById('adv-sum-criteria2-val');

            const sumCol = sumColEl ? sumColEl.value : '';
            const crit1Val = crit1ValEl ? crit1ValEl.value : '';
            const crit2Val = crit2ValEl ? crit2ValEl.value : '';

            const sumifsName = formulaLang === 'TR' ? 'ÇOKETOPLA' : 'SUMIFS';

            formula = `=${sumifsName}(${sumCol}${sep} A2:A6${sep} "${crit1Val}"${sep} B2:B6${sep} "${crit2Val}")`;
        } else if (AppState.currentAdvType === 'countifs') {
            const crit1ValEl = document.getElementById('adv-count-criteria1-val');
            const crit2ValEl = document.getElementById('adv-count-criteria2-val');

            const crit1Val = crit1ValEl ? crit1ValEl.value : '';
            const crit2Val = crit2ValEl ? crit2ValEl.value : '';

            const countifsName = formulaLang === 'TR' ? 'ÇOKEĞERSAY' : 'COUNTIFS';

            formula = `=${countifsName}(A2:A6${sep} "${crit1Val}"${sep} B2:B6${sep} "${crit2Val}")`;
        }

        formulaTextEl.textContent = formula;
    },

    async runAnimation() {
        const btn = document.getElementById('btn-run-adv-lookup');
        if (!btn) return;
        btn.disabled = true;
        btn.textContent = "Simüle Ediliyor...";

        // Reset styles
        document.querySelectorAll('#adv-lookup-grid td').forEach(td => {
            td.classList.remove('cell-scanning', 'cell-matched');
        });
        document.querySelectorAll('#adv-lookup-grid tr').forEach(tr => {
            tr.classList.remove('row-scanning', 'row-matched');
        });

        const explanationEl = document.getElementById('adv-lookup-explanation');
        const resultValEl = document.getElementById('adv-lookup-result-val');
        if (resultValEl) resultValEl.textContent = "...";

        if (AppState.currentAdvType === 'index-match') {
            const valEl = document.getElementById('adv-im-lookup-val');
            const retColEl = document.getElementById('adv-im-return-col');

            const val = valEl ? valEl.value : '';
            const retCol = retColEl ? retColEl.value : 'B2:B5';
            
            let targetColIdx = 2; // B
            let targetColLetter = 'B';

            if (retCol.includes('C')) { targetColIdx = 3; targetColLetter = 'C'; }
            if (retCol.includes('D')) { targetColIdx = 4; targetColLetter = 'D'; }

            const rows = [
                { id: 'adv-row-2', key: 'U-101', name: 'Civata', price: '5 TL', stock: '1500' },
                { id: 'adv-row-3', key: 'U-102', name: 'Somun', price: '3 TL', stock: '2500' },
                { id: 'adv-row-4', key: 'U-103', name: 'Rulman', price: '45 TL', stock: '300' },
                { id: 'adv-row-5', key: 'U-104', name: 'Dişli', price: '120 TL', stock: '80' }
            ];

            let matchedRowObj = null;
            let matchedIndex = -1;

            // 1. Run MATCH (KAÇINCI) step
            for (let i = 0; i < rows.length; i++) {
                const rowObj = rows[i];
                const rowEl = document.getElementById(rowObj.id);
                if (!rowEl) continue;

                const cellCodeEl = rowEl.cells[1];
                rowEl.classList.add('row-scanning');
                if (cellCodeEl) cellCodeEl.classList.add('cell-scanning');

                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>Adım 1: KAÇINCI (MATCH) Çalışıyor...</strong><br>A sütununda (A2:A5) <code>"${val}"</code> değeri aranıyor. <br>Şu an satır ${i + 2} kontrol ediliyor: <strong>${rowObj.key}</strong>`;
                }
                await new Promise(resolve => setTimeout(resolve, 800));

                if (rowObj.key === val) {
                    rowEl.classList.remove('row-scanning');
                    rowEl.classList.add('row-matched');
                    if (cellCodeEl) {
                        cellCodeEl.classList.remove('cell-scanning');
                        cellCodeEl.classList.add('cell-matched');
                    }
                    matchedRowObj = rowObj;
                    matchedIndex = i + 1; // 1-indexed relative inside A2:A5
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>KAÇINCI Sonucu Bulundu:</strong> <code>"${val}"</code> değeri aralıkta <strong>${matchedIndex}. sırada</strong> (Excel Satırı: ${i + 2}) konumlandı!`;
                    }
                    await new Promise(resolve => setTimeout(resolve, 1000));
                    break;
                } else {
                    rowEl.classList.remove('row-scanning');
                    if (cellCodeEl) cellCodeEl.classList.remove('cell-scanning');
                }
            }

            if (matchedRowObj) {
                // 2. Run INDEX (İNDİS) step
                const matchedRowEl = document.getElementById(matchedRowObj.id);
                const targetCell = matchedRowEl.cells[targetColIdx];
                
                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>Adım 2: İNDİS (INDEX) Çalışıyor...</strong><br>Döndürülecek sütunda (${targetColLetter}2:${targetColLetter}5) <strong>${matchedIndex}. sıradaki</strong> hücreye gidiliyor...`;
                }
                await new Promise(resolve => setTimeout(resolve, 1000));

                if (targetCell) {
                    targetCell.classList.add('cell-matched');
                    const finalVal = targetCell.textContent;
                    
                    if (resultValEl) resultValEl.textContent = finalVal;
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>Arama Tamamlandı!</strong><br>1. <code>KAÇINCI</code> ile <code>"${val}"</code> kodunun <strong>${matchedIndex}. sırada</strong> olduğu belirlendi.<br>2. <code>İNDİS</code> ile ${targetColLetter} sütununun ${matchedIndex}. sırasındaki değer çekildi: <strong>${finalVal}</strong>.`;
                    }
                }
            } else {
                if (resultValEl) resultValEl.textContent = "#YOK";
                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>Arama Başarısız!</strong> <code>"${val}"</code> değeri aralıkta bulunamadı. Formül <strong>#YOK</strong> hatası verdi.`;
                }
            }

        } else if (AppState.currentAdvType === 'sumifs') {
            // SUMIFS (ÇOKETOPLA)
            const sumColEl = document.getElementById('adv-sum-col');
            const crit1ValEl = document.getElementById('adv-sum-criteria1-val');
            const crit2ValEl = document.getElementById('adv-sum-criteria2-val');

            const sumCol = sumColEl ? sumColEl.value : 'C2:C6';
            const crit1Val = crit1ValEl ? crit1ValEl.value : 'CNC-1';
            const crit2Val = crit2ValEl ? crit2ValEl.value : 'Gündüz';

            let sumColIdx = 3; // C (Üretim Miktarı)
            let sumColLetter = 'C';
            if (sumCol.includes('D')) { sumColIdx = 4; sumColLetter = 'D'; }

            const rows = [
                { id: 'adv-row-2', machine: 'CNC-1', shift: 'Gündüz', qty: 150, scrap: 5 },
                { id: 'adv-row-3', machine: 'CNC-2', shift: 'Gece', qty: 120, scrap: 8 },
                { id: 'adv-row-4', machine: 'CNC-1', shift: 'Gece', qty: 180, scrap: 12 },
                { id: 'adv-row-5', machine: 'Montaj', shift: 'Gündüz', qty: 200, scrap: 2 },
                { id: 'adv-row-6', machine: 'CNC-2', shift: 'Gündüz', qty: 140, scrap: 4 }
            ];

            let runningSum = 0;
            if (explanationEl) {
                explanationEl.innerHTML = `<strong>ÇOKETOPLA (SUMIFS) Başlatıldı...</strong><br>Kriterler: Makine = <strong>"${crit1Val}"</strong> ve Vardiya = <strong>"${crit2Val}"</strong> olan satırlar taranacak ve ${sumColLetter} sütunundaki değerler toplanacak.`;
            }
            await new Promise(resolve => setTimeout(resolve, 1200));

            for (let i = 0; i < rows.length; i++) {
                const rowObj = rows[i];
                const rowEl = document.getElementById(rowObj.id);
                if (!rowEl) continue;

                rowEl.classList.add('row-scanning');
                const cellM1 = rowEl.cells[1]; // Col A (Makine)
                const cellV2 = rowEl.cells[2]; // Col B (Vardiya)
                const cellSum = rowEl.cells[sumColIdx]; // Col C or D

                if (cellM1) cellM1.classList.add('cell-scanning');
                if (cellV2) cellV2.classList.add('cell-scanning');

                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>Satır ${i + 2} taranıyor...</strong><br>Makine: <code>"${rowObj.machine}"</code> vs <code>"${crit1Val}"</code><br>Vardiya: <code>"${rowObj.shift}"</code> vs <code>"${crit2Val}"</code>`;
                }
                await new Promise(resolve => setTimeout(resolve, 1000));

                const match1 = (rowObj.machine === crit1Val);
                const match2 = (rowObj.shift === crit2Val);

                if (cellM1) cellM1.classList.remove('cell-scanning');
                if (cellV2) cellV2.classList.remove('cell-scanning');

                if (match1 && match2) {
                    rowEl.classList.remove('row-scanning');
                    rowEl.classList.add('row-matched');
                    if (cellM1) cellM1.classList.add('cell-matched');
                    if (cellV2) cellV2.classList.add('cell-matched');
                    if (cellSum) cellSum.classList.add('cell-matched');

                    const valToSum = (sumColIdx === 3) ? rowObj.qty : rowObj.scrap;
                    runningSum += valToSum;
                    if (resultValEl) resultValEl.textContent = runningSum;

                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>KOŞUL SAĞLANDI!</strong> Satır ${i + 2} kriterlere uyuyor.<br>${sumColLetter} sütunundaki <strong>${valToSum}</strong> değeri toplama ekleniyor. Güncel Toplam: <strong>${runningSum}</strong>`;
                    }
                    await new Promise(resolve => setTimeout(resolve, 1200));
                } else {
                    rowEl.classList.remove('row-scanning');
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>Eşleşmedi.</strong> Satır ${i + 2} kriterleri tam sağlamıyor. Toplama eklenmedi.`;
                    }
                    await new Promise(resolve => setTimeout(resolve, 800));
                }
            }

            if (explanationEl) {
                explanationEl.innerHTML = `<strong>Simülasyon Bitti!</strong><br>Makine <code>"${crit1Val}"</code> ve Vardiya <code>"${crit2Val}"</code> kriterlerini sağlayan satırların ${sumColLetter} sütun değerleri toplandı.<br>Toplam Sonuç: <strong>${runningSum}</strong>`;
            }

        } else if (AppState.currentAdvType === 'countifs') {
            // COUNTIFS (ÇOKEĞERSAY)
            const crit1ValEl = document.getElementById('adv-count-criteria1-val');
            const crit2ValEl = document.getElementById('adv-count-criteria2-val');

            const crit1Val = crit1ValEl ? crit1ValEl.value : 'CNC-1';
            const crit2Val = crit2ValEl ? crit2ValEl.value : 'Gece';

            const rows = [
                { id: 'adv-row-2', machine: 'CNC-1', shift: 'Gündüz' },
                { id: 'adv-row-3', machine: 'CNC-2', shift: 'Gece' },
                { id: 'adv-row-4', machine: 'CNC-1', shift: 'Gece' },
                { id: 'adv-row-5', machine: 'Montaj', shift: 'Gündüz' },
                { id: 'adv-row-6', machine: 'CNC-2', shift: 'Gündüz' }
            ];

            let runningCount = 0;
            if (explanationEl) {
                explanationEl.innerHTML = `<strong>ÇOKEĞERSAY (COUNTIFS) Başlatıldı...</strong><br>Kriterler: Makine = <strong>"${crit1Val}"</strong> ve Vardiya = <strong>"${crit2Val}"</strong> olan satırlar sayılacak.`;
            }
            await new Promise(resolve => setTimeout(resolve, 1200));

            for (let i = 0; i < rows.length; i++) {
                const rowObj = rows[i];
                const rowEl = document.getElementById(rowObj.id);
                if (!rowEl) continue;

                rowEl.classList.add('row-scanning');
                const cellM1 = rowEl.cells[1];
                const cellV2 = rowEl.cells[2];

                if (cellM1) cellM1.classList.add('cell-scanning');
                if (cellV2) cellV2.classList.add('cell-scanning');

                if (explanationEl) {
                    explanationEl.innerHTML = `<strong>Satır ${i + 2} taranıyor...</strong><br>Makine: <code>"${rowObj.machine}"</code> vs <code>"${crit1Val}"</code><br>Vardiya: <code>"${rowObj.shift}"</code> vs <code>"${crit2Val}"</code>`;
                }
                await new Promise(resolve => setTimeout(resolve, 1000));

                const match1 = (rowObj.machine === crit1Val);
                const match2 = (rowObj.shift === crit2Val);

                if (cellM1) cellM1.classList.remove('cell-scanning');
                if (cellV2) cellV2.classList.remove('cell-scanning');

                if (match1 && match2) {
                    rowEl.classList.remove('row-scanning');
                    rowEl.classList.add('row-matched');
                    if (cellM1) cellM1.classList.add('cell-matched');
                    if (cellV2) cellV2.classList.add('cell-matched');

                    runningCount++;
                    if (resultValEl) resultValEl.textContent = runningCount;

                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>KOŞUL SAĞLANDI!</strong> Satır ${i + 2} kriterlere uyuyor.<br>Sayaç 1 artırıldı. Güncel Adet: <strong>${runningCount}</strong>`;
                    }
                    await new Promise(resolve => setTimeout(resolve, 1200));
                } else {
                    rowEl.classList.remove('row-scanning');
                    if (explanationEl) {
                        explanationEl.innerHTML = `<strong>Eşleşmedi.</strong> Satır ${i + 2} kriterleri sağlamıyor.`;
                    }
                    await new Promise(resolve => setTimeout(resolve, 800));
                }
            }

            if (explanationEl) {
                explanationEl.innerHTML = `<strong>Simülasyon Bitti!</strong><br>Makine <code>"${crit1Val}"</code> ve Vardiya <code>"${crit2Val}"</code> kriterlerini sağlayan toplam satır adedi sayıldı.<br>Toplam Eşleşen Adet: <strong>${runningCount}</strong>`;
            }
        }

        btn.disabled = false;
        btn.textContent = "Simüle Et & Görselleştir";
    }
};
