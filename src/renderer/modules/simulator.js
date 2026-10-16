// IE-Excel Pro v2.0 — Hücre Sabitleme Simülatörü Modülü
const Simulator = {
    state: {
        refType: 'relative', // 'relative', 'absolute', 'row', 'col'
        startCell: { row: 1, col: 1 }, // A1
        destCell: { row: 2, col: 2 }, // B2
        currentDx: 0, // offset
        currentDy: 0  // offset
    },

    init() {
        const radioInputs = document.querySelectorAll('input[name="ref-type"]');
        radioInputs.forEach(radio => {
            radio.addEventListener('change', (e) => {
                this.state.refType = e.target.value;
                this.updateFormula();
            });
        });

        const dragButtons = document.querySelectorAll('.btn-drag');
        dragButtons.forEach(btn => {
            btn.addEventListener('click', () => {
                const dir = btn.getAttribute('data-dir');
                this.moveFormula(dir);
            });
        });

        const resetBtn = document.getElementById('btn-reset-sim');
        if (resetBtn) {
            resetBtn.addEventListener('click', () => {
                this.reset();
            });
        }

        this.reset();
    },

    reset() {
        this.state.currentDx = 0;
        this.state.currentDy = 0;
        this.state.refType = 'relative';
        const relRadio = document.querySelector('input[name="ref-type"][value="relative"]');
        if (relRadio) relRadio.checked = true;
        this.updateFormula();
    },

    moveFormula(direction) {
        let newDx = this.state.currentDx;
        let newDy = this.state.currentDy;

        if (direction === 'up') newDy--;
        if (direction === 'down') newDy++;
        if (direction === 'left') newDx--;
        if (direction === 'right') newDx++;

        const targetColIdx = 2 + newDx;
        const targetRowIdx = 2 + newDy;

        if (targetColIdx >= 2 && targetColIdx <= 3 && targetRowIdx >= 1 && targetRowIdx <= 3) {
            this.state.currentDx = newDx;
            this.state.currentDy = newDy;
            this.updateFormula();
        } else {
            if (typeof showToast === 'function') {
                showToast("Simülatör sınırlarının dışına çıkamazsınız!", true);
            } else {
                Toast.error("Simülatör sınırlarının dışına çıkamazsınız!");
            }
        }
    },

    getColName(index) {
        return String.fromCharCode(64 + index);
    },

    updateFormula() {
        const startDestRow = 2;
        const startDestCol = 2; // B
        const destColIdx = startDestCol + this.state.currentDx;
        const destRowIdx = startDestRow + this.state.currentDy;
        const destCellName = this.getColName(destColIdx) + destRowIdx;

        let refColIdx = 1;
        let refRowIdx = 1;

        let colDollar = '';
        let rowDollar = '';

        if (this.state.refType === 'relative') {
            refColIdx = 1 + this.state.currentDx;
            refRowIdx = 1 + this.state.currentDy;
        } else if (this.state.refType === 'absolute') {
            colDollar = '$';
            rowDollar = '$';
            refColIdx = 1;
            refRowIdx = 1;
        } else if (this.state.refType === 'row') {
            rowDollar = '$';
            refColIdx = 1 + this.state.currentDx;
            refRowIdx = 1;
        } else if (this.state.refType === 'col') {
            colDollar = '$';
            refColIdx = 1;
            refRowIdx = 1 + this.state.currentDy;
        }

        const startFormula = `${colDollar}A${rowDollar}1`;
        const startFormulaEl = document.getElementById('start-formula-text');
        if (startFormulaEl) startFormulaEl.textContent = '=' + startFormula;

        const currentFormula = `${colDollar}${this.getColName(refColIdx)}${rowDollar}${refRowIdx}`;
        const currentFormulaEl = document.getElementById('current-formula-text');
        if (currentFormulaEl) currentFormulaEl.textContent = '=' + currentFormula;
        
        const currentDestCellEl = document.getElementById('current-dest-cell');
        if (currentDestCellEl) currentDestCellEl.textContent = `${destCellName} hücresi`;

        document.querySelectorAll('.sim-excel-grid td').forEach(td => {
            td.classList.remove('target-cell', 'referenced-cell');
            const valSpan = td.querySelector('.cell-ref-tag');
            if (valSpan) valSpan.remove();
        });

        const targetCellId = `cell-${destCellName}`;
        const targetCellEl = document.getElementById(targetCellId);
        
        const refCellName = this.getColName(refColIdx) + refRowIdx;
        const refCellId = `cell-${refCellName}`;
        const refCellEl = document.getElementById(refCellId);

        let explanationText = "";
        let readValue = "Boş / Sınır Dışı";

        const refCellNameEl = document.getElementById('referenced-cell-name');
        if (refCellEl) {
            refCellEl.classList.add('referenced-cell');
            refCellEl.insertAdjacentHTML('beforeend', `<span class="cell-ref-tag">Okunan (${refCellName})</span>`);
            readValue = refCellEl.firstChild.textContent.trim();
            if (refCellNameEl) refCellNameEl.textContent = `${refCellName} (Değer: ${readValue})`;
        } else {
            if (refCellNameEl) refCellNameEl.textContent = `${refCellName} (Grid Dışı!)`;
        }

        if (targetCellEl) {
            targetCellEl.classList.add('target-cell');
            targetCellEl.insertAdjacentHTML('beforeend', `<span class="cell-ref-tag">Formül (= ${currentFormula})</span>`);
        }

        if (this.state.refType === 'relative') {
            explanationText = `<strong>Sabitleme Yok (Relative):</strong> Formül hücresi ${this.getColName(startDestCol)}${startDestRow} konumundan ${destCellName} konumuna kaydı (Yatay: ${this.state.currentDx}, Dikey: ${this.state.currentDy}). Sabitleme olmadığı için aranan hücre de aynı oranda kayarak <strong>${refCellName}</strong> oldu. Excel'de formülü aşağı/sağa sürüklediğinizde en sık gerçekleşen olay budur.`;
        } else if (this.state.refType === 'absolute') {
            explanationText = `<strong>Tam Sabitleme (Absolute):</strong> Hem sütun hem satırın önüne <code>$</code> işareti koyuldu (<code>$A$1</code>). Formülü hangi yöne sürüklerseniz sürükleyin, formül kilitli kalır ve daima ilk hücreyi (<strong>A1</strong>) okur. Sabit bir katsayı veya vergi oranı hücresine başvururken bu yöntemi kullanmalısınız.`;
        } else if (this.state.refType === 'row') {
            explanationText = `<strong>Satır Sabitleme (Row Absolute):</strong> Sadece satır sayısının önüne <code>$</code> koyuldu (<code>A$1</code>). Sütun serbest bırakıldı, satır kilitlendi. Formül aşağı kaydırılsa dahi satır numarası hep 1 olarak kalır; ancak sağa/sola sürüklendiğinde sütun harfi serbestçe kayar. Matris tablolarında (örneğin çarpım tablosu) çok kullanılır.`;
        } else if (this.state.refType === 'col') {
            explanationText = `<strong>Sütun Sabitleme (Col Absolute):</strong> Sadece sütun harfinin önüne <code>$</code> koyuldu (<code>$A1</code>). Sütun kilitlendi, satır serbest bırakıldı. Formül sağa kaydırılsa dahi hep A sütununu okur; fakat aşağı/yukarı sürüklendiğinde satır numarası serbestçe kayar. Satır bazlı veri listelerinden değer okurken faydalıdır.`;
        }

        const simExplanationEl = document.getElementById('sim-explanation');
        if (simExplanationEl) simExplanationEl.innerHTML = explanationText;
    }
};
