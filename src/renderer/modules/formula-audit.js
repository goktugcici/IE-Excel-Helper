// IE-Excel Pro v2.0 — Formula Auditor Module (formula-audit.js)
// Scans cell formulas for broken references, circular paths, volatile functions, and magic numbers

const FormulaAudit = {
    init() {
        const auditBtn = document.getElementById('btn-audit-formulas');
        if (auditBtn) {
            auditBtn.addEventListener('click', () => this.audit());
        }

        AppState.on('excelDataLoaded', () => this.resetAuditor());
        AppState.on('excelDataCleared', () => this.resetAuditor());
    },

    resetAuditor() {
        const badge = document.getElementById('audit-stats-badge');
        if (badge) badge.textContent = AppState.loadedExcelData ? "Dosya Hazır" : "Analiz Edilmedi";

        const errEl = document.getElementById('audit-stat-errors');
        const warnEl = document.getElementById('audit-stat-warnings');
        const hardEl = document.getElementById('audit-stat-hardcoded');
        if (errEl) errEl.textContent = "0";
        if (warnEl) warnEl.textContent = "0";
        if (hardEl) hardEl.textContent = "0";

        const list = document.getElementById('audit-issues-list');
        if (list) {
            list.innerHTML = `
                <div style="text-align: center; color: var(--text-secondary); padding: 2rem 0; font-size: 0.9rem;">
                    Taramayı başlatmak için sol taraftaki denetim butonuna tıklayın.
                </div>
            `;
        }
    },

    colIndexToLabel(idx) {
        let label = '';
        let num = idx;
        while (num >= 0) {
            label = String.fromCharCode((num % 26) + 65) + label;
            num = Math.floor(num / 26) - 1;
        }
        return label;
    },

    colLabelToIndex(label) {
        let idx = 0;
        const clean = label.replace(/[^A-Z]/gi, '').toUpperCase();
        for (let i = 0; i < clean.length; i++) {
            idx = idx * 26 + (clean.charCodeAt(i) - 64);
        }
        return idx - 1;
    },

    isCellInsideRange(c, r, col1, row1, col2, row2) {
        const minC = Math.min(col1, col2);
        const maxC = Math.max(col1, col2);
        const minR = Math.min(row1, row2);
        const maxR = Math.max(row1, row2);
        return c >= minC && c <= maxC && r >= minR && r <= maxR;
    },

    checkCircular(formulaText, colIndex, rowIndex) {
        // Strip string literals first so text inside quotes isn't considered cell references
        const textWithoutStrings = formulaText.replace(/"[^"]*"/g, '');

        // 1. Check range references like A1:B10 or $A$1:$B$10
        const rangeRegex = /\$?([A-Za-z]+)\$?([0-9]+)\s*:\s*\$?([A-Za-z]+)\$?([0-9]+)/g;
        let match;
        while ((match = rangeRegex.exec(textWithoutStrings)) !== null) {
            const c1 = this.colLabelToIndex(match[1]);
            const r1 = parseInt(match[2], 10);
            const c2 = this.colLabelToIndex(match[3]);
            const r2 = parseInt(match[4], 10);
            if (this.isCellInsideRange(colIndex, rowIndex + 1, c1, r1, c2, r2)) {
                return true;
            }
        }

        // 2. Check individual cell references like A1 or $A$1
        const singleRegex = /(?<![A-Za-z0-9_\$])\$?([A-Za-z]+)\$?([0-9]+)(?![A-Za-z0-9_])/g;
        while ((match = singleRegex.exec(textWithoutStrings)) !== null) {
            const c = this.colLabelToIndex(match[1]);
            const rowNum = parseInt(match[2], 10);
            if (c === colIndex && rowNum === rowIndex + 1) {
                return true;
            }
        }

        return false;
    },

    audit() {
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

        const rows = activeSheet.rows;
        const issues = [];
        let totalFormulas = 0;
        let errorCount = 0;
        let warningCount = 0;
        let hardcodedCount = 0;

        // Common Excel error codes
        const errorDefinitions = [
            { code: '#REF!', tr: 'Kırık Referans Hatası (#REF!)', en: 'Broken Reference Error (#REF!)', descTr: 'Formül silinmiş veya geçersiz bir hücre koordinatına başvuruyor.', descEn: 'Formula references a deleted or invalid cell coordinate.' },
            { code: '#BAŞV!', tr: 'Kırık Başvuru Hatası (#BAŞV!)', en: 'Broken Reference Error (#BAŞV!)', descTr: 'Formül silinmiş veya geçersiz bir hücreye başvuruyor.', descEn: 'Formula references a deleted or invalid cell.' },
            { code: '#VALUE!', tr: 'Değer Hatası (#VALUE!)', en: 'Value Error (#VALUE!)', descTr: 'Yanlış veri tipi veya metinle matematiksel işlem hatası.', descEn: 'Incorrect data type in formula calculation.' },
            { code: '#DEĞER!', tr: 'Değer Hatası (#DEĞER!)', en: 'Value Error (#DEĞER!)', descTr: 'Yanlış veri tipi veya metinle matematiksel işlem hatası.', descEn: 'Incorrect data type in formula calculation.' },
            { code: '#DIV/0!', tr: 'Sıfıra Bölme Hatası (#DIV/0!)', en: 'Division by Zero Error (#DIV/0!)', descTr: 'Formülde payda 0 veya boş bir hücreye bölünüyor.', descEn: 'Formula divides by zero or an empty cell.' },
            { code: '#SAYI/0!', tr: 'Sıfıra Bölme Hatası (#SAYI/0!)', en: 'Division by Zero Error (#SAYI/0!)', descTr: 'Formülde payda 0 veya boş bir hücreye bölünüyor.', descEn: 'Formula divides by zero or an empty cell.' },
            { code: '#NAME?', tr: 'Bilinmeyen İsim Hatası (#NAME?)', en: 'Unknown Function Name (#NAME?)', descTr: 'Formül adı veya ad tanımlaması hatalı yazılmış.', descEn: 'Formula name is misspelled or invalid.' },
            { code: '#AD?', tr: 'Bilinmeyen İsim Hatası (#AD?)', en: 'Unknown Function Name (#AD?)', descTr: 'Formül adı veya ad tanımlaması hatalı yazılmış.', descEn: 'Formula name is misspelled or invalid.' },
            { code: '#N/A', tr: 'Yok / Değer Bulunamadı (#N/A)', en: 'Not Available Error (#N/A)', descTr: 'Arama fonksiyonu eşleşen değer bulamadı.', descEn: 'Lookup function could not find matching value.' },
            { code: '#YOK', tr: 'Yok / Değer Bulunamadı (#YOK)', en: 'Not Available Error (#YOK)', descTr: 'Arama fonksiyonu eşleşen değer bulamadı.', descEn: 'Lookup function could not find matching value.' }
        ];

        // Traverse cells
        for (let r = 0; r < rows.length; r++) {
            const row = rows[r];
            if (!row) continue;

            for (let c = 0; c < row.length; c++) {
                let cellVal = row[c];

                if (typeof cellVal === 'string' && cellVal.startsWith('=')) {
                    totalFormulas++;
                    const formulaText = cellVal.substring(1);
                    const colLetter = this.colIndexToLabel(c);
                    const cellCoord = `${colLetter}${r + 1}`;

                    // 1. Broken reference and Excel error checks
                    let foundError = null;
                    for (const errDef of errorDefinitions) {
                        if (formulaText.includes(errDef.code)) {
                            foundError = errDef;
                            break;
                        }
                    }

                    if (foundError) {
                        errorCount++;
                        issues.push({
                            cell: cellCoord,
                            formula: cellVal,
                            level: 'error',
                            title: lang === 'TR' ? foundError.tr : foundError.en,
                            desc: lang === 'TR' ? foundError.descTr : foundError.descEn,
                            tip: lang === 'TR' ? 'Hücre başvurusunu ve fonksiyon parametrelerini kontrol edin.' : 'Check the cell reference and function arguments.'
                        });
                        continue;
                    }

                    // 2. Circular reference check (single cell + range references like A1:A10)
                    const isCircular = this.checkCircular(formulaText, c, r);

                    if (isCircular) {
                        errorCount++;
                        issues.push({
                            cell: cellCoord,
                            formula: cellVal,
                            level: 'error',
                            title: lang === 'TR' ? 'Döngüsel Başvuru Hatası' : 'Circular Reference Error',
                            desc: lang === 'TR' ? `Formül kendisini hesaplamak için ${cellCoord} hücresine başvuruyor.` : `Formula references own cell ${cellCoord} for calculation.`,
                            tip: lang === 'TR' ? 'Hücrenin kendi koordinatını formül içerisinden çıkarın.' : 'Remove the cell own coordinate from the formula expression.'
                        });
                        continue;
                    }

                    // 3. Volatile functions check
                    const volatileFuncs = [
                        'TODAY', 'BUGÜN',
                        'NOW', 'ŞİMDİ',
                        'INDIRECT', 'DOLAYLI',
                        'OFFSET', 'KAYDIR',
                        'RAND', 'SAYI_ÜRET',
                        'RANDBETWEEN', 'RASTGELEARADA'
                    ];

                    const containsVolatile = volatileFuncs.some(func => {
                        const regex = new RegExp(`\\b${func}\\b`, 'i');
                        return regex.test(formulaText);
                    });

                    if (containsVolatile) {
                        warningCount++;
                        issues.push({
                            cell: cellCoord,
                            formula: cellVal,
                            level: 'warning',
                            title: lang === 'TR' ? 'Volatil (Uçucu) Formül Uyarısı' : 'Volatile Function Warning',
                            desc: lang === 'TR' ? 'Excel\'deki volatil fonksiyonlar her hücre değişiminde yeniden tetiklenerek hızı yavaşlatır.' : 'Volatile functions trigger recalculation on every sheet edit, slowing down Excel.',
                            tip: lang === 'TR' ? 'Eğer mümkünse bu formülü statik değerlerle veya daha stabil formüllerle değiştirin.' : 'If possible, replace this function with static cell references or other stable formulas.'
                        });
                    }

                    // 4. Hardcoded numbers check (magic numbers in calculations)
                    const mathWithNumbersRegex = /[+\-*/^]\s*\b\d+(?:\.\d+)?\b/g;
                    const hasHardcodedNum = mathWithNumbersRegex.test(formulaText);

                    if (hasHardcodedNum) {
                        hardcodedCount++;
                        issues.push({
                            cell: cellCoord,
                            formula: cellVal,
                            level: 'info',
                            title: lang === 'TR' ? 'Gömülü Sihirli Sayı Riski' : 'Hardcoded Number Risk',
                            desc: lang === 'TR' ? 'Hesaplamalarda doğrudan sayıların kullanılması dinamik güncellemeyi engeller.' : 'Using direct numeric literals inside calculation steps prevents dynamic updates.',
                            tip: lang === 'TR' ? 'Sayıları ayrı bir parametre hücresine alıp formülü o hücreye bağlayın.' : 'Move raw numbers into separate configuration cells and reference them.'
                        });
                    }
                }
            }
        }

        // Update stats
        const errEl = document.getElementById('audit-stat-errors');
        const warnEl = document.getElementById('audit-stat-warnings');
        const hardEl = document.getElementById('audit-stat-hardcoded');
        if (errEl) errEl.textContent = errorCount;
        if (warnEl) warnEl.textContent = warningCount;
        if (hardEl) hardEl.textContent = hardcodedCount;

        const badge = document.getElementById('audit-stats-badge');
        if (badge) {
            if (errorCount > 0) {
                badge.textContent = lang === 'TR' ? "Kritik Sorunlar Var" : "Critical Issues";
                badge.style.backgroundColor = 'var(--error-red)';
            } else if (warningCount > 0 || hardcodedCount > 0) {
                badge.textContent = lang === 'TR' ? "Uyarılar Var" : "Warnings Found";
                badge.style.backgroundColor = 'var(--warning-orange)';
            } else {
                badge.textContent = lang === 'TR' ? "Temiz Tablo" : "Clean Sheet";
                badge.style.backgroundColor = 'var(--excel-green)';
            }
        }

        // Render issues list
        const list = document.getElementById('audit-issues-list');
        if (!list) return;

        if (issues.length === 0) {
            list.innerHTML = `
                <div style="text-align: center; color: var(--excel-green); padding: 2.5rem 0; font-size: 0.95rem; font-weight: 600;">
                    🎉 Harika! Tabloda hiçbir formül hatası veya riski bulunamadı.
                </div>
            `;
            return;
        }

        list.innerHTML = issues.map(issue => {
            const badgeColor = issue.level === 'error' ? 'var(--error-red)' : (issue.level === 'warning' ? 'var(--warning-orange)' : 'var(--accent-blue)');
            const levelLabel = issue.level === 'error' ? (lang === 'TR' ? 'HATA' : 'ERROR') : (issue.level === 'warning' ? (lang === 'TR' ? 'UYARI' : 'WARNING') : (lang === 'TR' ? 'RİSK' : 'RISK'));
            
            return `
                <div class="recent-file-item" style="cursor: default; padding: 1rem; border-left: 4px solid ${badgeColor}; display: flex; flex-direction: column; gap: 0.5rem; background-color: rgba(255,255,255,0.015);">
                    <div style="display: flex; justify-content: space-between; align-items: center;">
                        <strong style="font-size: 0.95rem; color: #f1f5f9;">${issue.title}</strong>
                        <span class="badge" style="background-color: ${badgeColor}; color: white; font-size: 0.7rem;">${levelLabel} - Hücre ${issue.cell}</span>
                    </div>
                    <code style="font-family: var(--font-mono); font-size: 0.85rem; color: var(--accent-cyan); background-color: rgba(0,0,0,0.3); padding: 0.2rem 0.5rem; border-radius: 4px; align-self: flex-start;">${issue.formula}</code>
                    <p style="font-size: 0.8rem; color: var(--text-secondary); line-height: 1.4;">${issue.desc}</p>
                    <div style="font-size: 0.8rem; color: var(--excel-green-light); font-weight: 500; margin-top: 0.25rem;">
                        💡 Çözüm Önerisi: ${issue.tip}
                    </div>
                </div>
            `;
        }).join('');

        Toast.success(lang === 'TR' ? "Formül denetimi başarıyla tamamlandı!" : "Formula audit completed successfully!");
    }
};

window.FormulaAudit = FormulaAudit;
