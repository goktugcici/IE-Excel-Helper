// IE-Excel Pro v2.0 — EĞER (IF) Karar Sihirbazı Modülü
const IfBuilder = {
    init() {
        const isNestedCheck = document.getElementById('if-nested-check');
        if (!isNestedCheck) return;

        const ifInputs = [
            'if-nested-check', 'if-cond-op1', 'if-cond-val1', 'if-true-val1',
            'if-cond-op2', 'if-cond-val2', 'if-true-val2', 'if-false-val'
        ];

        ifInputs.forEach(id => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('input', () => this.updateFormula());
            }
        });

        isNestedCheck.addEventListener('change', (e) => {
            const nestedBlock = document.getElementById('if-block-nested');
            const nestedFlow = document.getElementById('flow-nested-container');
            const simpleFlowResult = document.getElementById('flow-res1-no');

            if (e.target.checked) {
                if (nestedBlock) nestedBlock.classList.remove('hidden');
                if (nestedFlow) nestedFlow.classList.remove('hidden');
                if (simpleFlowResult) simpleFlowResult.classList.add('hidden');
            } else {
                if (nestedBlock) nestedBlock.classList.add('hidden');
                if (nestedFlow) nestedFlow.classList.add('hidden');
                if (simpleFlowResult) simpleFlowResult.classList.remove('hidden');
            }
            this.updateFormula();
        });

        const testBtn = document.getElementById('btn-test-if');
        if (testBtn) {
            testBtn.addEventListener('click', () => {
                this.runTest();
            });
        }

        this.updateFormula();
    },

    updateFormula() {
        const nestedCheck = document.getElementById('if-nested-check');
        const isNested = nestedCheck ? nestedCheck.checked : false;
        
        const sep = AppState.currentSeparator;
        const formulaLang = AppState.currentLang;
        const fName = formulaLang === 'TR' ? 'EĞER' : 'IF';

        const op1El = document.getElementById('if-cond-op1');
        const lim1El = document.getElementById('if-cond-val1');
        const valTrue1El = document.getElementById('if-true-val1');
        
        const op2El = document.getElementById('if-cond-op2');
        const lim2El = document.getElementById('if-cond-val2');
        const valTrue2El = document.getElementById('if-true-val2');
        
        const valFalseEl = document.getElementById('if-false-val');

        const op1 = op1El ? op1El.value : '>';
        const lim1 = lim1El ? lim1El.value : '0';
        const valTrue1 = valTrue1El ? valTrue1El.value : '';
        
        const op2 = op2El ? op2El.value : '>';
        const lim2 = lim2El ? lim2El.value : '0';
        const valTrue2 = valTrue2El ? valTrue2El.value : '';
        
        const valFalse = valFalseEl ? valFalseEl.value : '';

        const fmt = (str) => {
            if (!str) return '""';
            if (isNaN(str) && !str.startsWith('"') && !str.endsWith('"')) {
                return `"${str}"`;
            }
            return str;
        };

        let formula = '';
        if (!isNested) {
            formula = `=${fName}(B2${op1}${lim1}${sep} ${fmt(valTrue1)}${sep} ${fmt(valFalse)})`;
        } else {
            formula = `=${fName}(B2${op1}${lim1}${sep} ${fmt(valTrue1)}${sep} ${fName}(B2${op2}${lim2}${sep} ${fmt(valTrue2)}${sep} ${fmt(valFalse)}))`;
        }

        const formulaTextEl = document.getElementById('if-formula-text');
        if (formulaTextEl) formulaTextEl.textContent = formula;

        // Update flowchart labels
        const flowCondLim1El = document.getElementById('flow-cond-lim1');
        if (flowCondLim1El) flowCondLim1El.textContent = lim1;
        const flowRes1YesEl = document.getElementById('flow-res1-yes');
        if (flowRes1YesEl) flowRes1YesEl.textContent = fmt(valTrue1);
        
        if (isNested) {
            const flowCondLim2El = document.getElementById('flow-cond-lim2');
            if (flowCondLim2El) flowCondLim2El.textContent = lim2;
            const flowRes2YesEl = document.getElementById('flow-res2-yes');
            if (flowRes2YesEl) flowRes2YesEl.textContent = fmt(valTrue2);
            const flowResFinalEl = document.getElementById('flow-res-final');
            if (flowResFinalEl) flowResFinalEl.textContent = fmt(valFalse);
        } else {
            const flowRes1NoEl = document.getElementById('flow-res1-no');
            if (flowRes1NoEl) flowRes1NoEl.textContent = fmt(valFalse);
        }
    },

    runTest() {
        const testInputEl = document.getElementById('if-test-input');
        const b2Val = testInputEl ? parseFloat(testInputEl.value) : NaN;
        if (isNaN(b2Val)) {
            showToast("Lütfen test için geçerli bir sayı girin!", true);
            return;
        }

        // Reset flowchart highlights
        document.querySelectorAll('.flowchart-box div').forEach(div => {
            div.classList.remove('flow-node-active');
        });

        const flowValEl = document.getElementById('flow-val');
        if (flowValEl) flowValEl.textContent = b2Val;
        const flowStartEl = document.getElementById('flow-start');
        if (flowStartEl) flowStartEl.classList.add('flow-node-active');

        const nestedCheck = document.getElementById('if-nested-check');
        const isNested = nestedCheck ? nestedCheck.checked : false;

        const op1El = document.getElementById('if-cond-op1');
        const lim1El = document.getElementById('if-cond-val1');
        const valTrue1El = document.getElementById('if-true-val1');
        
        const op2El = document.getElementById('if-cond-op2');
        const lim2El = document.getElementById('if-cond-val2');
        const valTrue2El = document.getElementById('if-true-val2');
        
        const valFalseEl = document.getElementById('if-false-val');

        const op1 = op1El ? op1El.value : '>';
        const lim1 = lim1El ? parseFloat(lim1El.value) : 0;
        const valTrue1 = valTrue1El ? valTrue1El.value : '';
        
        const op2 = op2El ? op2El.value : '>';
        const lim2 = lim2El ? parseFloat(lim2El.value) : 0;
        const valTrue2 = valTrue2El ? valTrue2El.value : '';
        
        const valFalse = valFalseEl ? valFalseEl.value : '';

        const checkCondition = (val, op, limit) => {
            if (op === '>=') return val >= limit;
            if (op === '>') return val > limit;
            if (op === '<=') return val <= limit;
            if (op === '<') return val < limit;
            if (op === '=') return val === limit;
            if (op === '<>') return val !== limit;
            return false;
        };

        const expEl = document.getElementById('if-explanation');
        let result = '';

        setTimeout(() => {
            const flowDec1El = document.getElementById('flow-dec1');
            if (flowDec1El) flowDec1El.classList.add('flow-node-active');
            
            const cond1Passed = checkCondition(b2Val, op1, lim1);
            
            setTimeout(() => {
                if (cond1Passed) {
                    const res1YesEl = document.getElementById('flow-res1-yes');
                    if (res1YesEl) res1YesEl.classList.add('flow-node-active');
                    result = valTrue1;
                    if (expEl) expEl.innerHTML = `<strong>Değerlendirme:</strong> B2 hücresindeki değer (${b2Val}), 1. koşulu (${op1} ${lim1}) sağladı. Bu nedenle formül <strong>"${valTrue1}"</strong> sonucunu üretti. Akış tamamlandı.`;
                } else {
                    if (!isNested) {
                        const res1NoEl = document.getElementById('flow-res1-no');
                        if (res1NoEl) res1NoEl.classList.add('flow-node-active');
                        result = valFalse;
                        if (expEl) expEl.innerHTML = `<strong>Değerlendirme:</strong> B2 hücresindeki değer (${b2Val}), 1. koşulu (${op1} ${lim1}) sağlamadı. Başka koşul da olmadığı için formül varsayılan Yanlış değerini yani <strong>"${valFalse}"</strong> sonucunu üretti.`;
                    } else {
                        const flowDec2El = document.getElementById('flow-dec2');
                        if (flowDec2El) flowDec2El.classList.add('flow-node-active');
                        
                        setTimeout(() => {
                            const cond2Passed = checkCondition(b2Val, op2, lim2);
                            
                            if (cond2Passed) {
                                const res2YesEl = document.getElementById('flow-res2-yes');
                                if (res2YesEl) res2YesEl.classList.add('flow-node-active');
                                result = valTrue2;
                                if (expEl) expEl.innerHTML = `<strong>Değerlendirme:</strong> B2 değeri (${b2Val}), 1. koşulu sağlamadı ancak 2. koşulu (${op2} ${lim2}) sağladı. Bu nedenle iç içe EĞER yapısı <strong>"${valTrue2}"</strong> sonucunu verdi.`;
                            } else {
                                const resFinalEl = document.getElementById('flow-res-final');
                                if (resFinalEl) resFinalEl.classList.add('flow-node-active');
                                result = valFalse;
                                if (expEl) expEl.innerHTML = `<strong>Değerlendirme:</strong> B2 değeri (${b2Val}), ne 1. koşulu ne de 2. koşulu sağladı. Tüm koşullar başarısız olduğu için en dıştaki varsayılan Yanlış değeri olan <strong>"${valFalse}"</strong> sonucuna ulaşıldı.`;
                            }
                        }, 800);
                    }
                }
            }, 800);
        }, 800);
    }
};
