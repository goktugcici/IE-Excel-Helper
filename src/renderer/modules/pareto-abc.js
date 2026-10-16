// IE-Excel Pro v2.0 — Pareto / ABC Analizi Modülü
const ParetoAbc = {
    data: [],

    init() {
        const addRowBtn = document.getElementById('btn-pareto-add-row');
        if (addRowBtn) {
            addRowBtn.addEventListener('click', () => this.addRow());
        }

        const analyzeBtn = document.getElementById('btn-pareto-analyze');
        if (analyzeBtn) {
            analyzeBtn.addEventListener('click', () => this.analyze());
        }

        const sampleBtn = document.getElementById('btn-pareto-sample');
        if (sampleBtn) {
            sampleBtn.addEventListener('click', () => this.loadSampleData());
        }

        const clearBtn = document.getElementById('btn-pareto-clear');
        if (clearBtn) {
            clearBtn.addEventListener('click', () => this.clear());
        }

        const copyTsvBtn = document.getElementById('btn-pareto-copy-tsv');
        if (copyTsvBtn) {
            copyTsvBtn.addEventListener('click', () => this.copyToTsv());
        }

        const downloadXlsxBtn = document.getElementById('btn-pareto-download-xlsx');
        if (downloadXlsxBtn) {
            downloadXlsxBtn.addEventListener('click', () => this.downloadAsXlsx());
        }

        // Load initial empty rows
        this.clear();
    },

    addRow(name = '', val = '') {
        const tbody = document.querySelector('#pareto-input-table tbody');
        if (!tbody) return;

        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td><input type="text" class="form-input row-name" value="${name}" placeholder="Örn: Cıvata Gevşemesi veya Ürün-A"></td>
            <td><input type="number" class="form-input row-val" value="${val}" placeholder="Örn: 150"></td>
            <td style="text-align: center;"><button class="btn-delete-row" title="Satırı Sil">×</button></td>
        `;

        // Delete button event listener
        tr.querySelector('.btn-delete-row').addEventListener('click', () => {
            tr.remove();
            if (tbody.children.length === 0) {
                this.addRow();
            }
        });

        tbody.appendChild(tr);
    },

    clear() {
        const tbody = document.querySelector('#pareto-input-table tbody');
        if (tbody) tbody.innerHTML = '';
        
        // Add 5 empty rows
        for (let i = 0; i < 5; i++) {
            this.addRow();
        }

        // Reset output summary badges
        document.getElementById('pareto-count-a').textContent = '0 Eleman';
        document.getElementById('pareto-count-b').textContent = '0 Eleman';
        document.getElementById('pareto-count-c').textContent = '0 Eleman';

        // Clear canvas
        const canvas = document.getElementById('canvas-pareto-chart');
        if (canvas) {
            const ctx = canvas.getContext('2d');
            ctx.clearRect(0, 0, canvas.width, canvas.height);
        }

        // Clear preview table
        const previewTable = document.getElementById('excel-preview-table-pareto');
        if (previewTable) previewTable.innerHTML = '';

        this.data = [];
    },

    loadSampleData() {
        const tbody = document.querySelector('#pareto-input-table tbody');
        if (tbody) tbody.innerHTML = '';

        const samples = [
            { name: 'Motor Arızası', val: 520 },
            { name: 'Kablo Temassızlığı', val: 280 },
            { name: 'Sensör Kalibrasyon Hatası', val: 140 },
            { name: 'Vida Eksikliği', val: 90 },
            { name: 'Yüzey Çiziği', val: 50 },
            { name: 'Ambalaj Yırtığı', val: 30 },
            { name: 'Etiket Kayması', val: 20 },
            { name: 'Boyutsal Sapma', val: 15 }
        ];

        samples.forEach(s => this.addRow(s.name, s.val));
        this.analyze();
    },

    analyze() {
        const rows = document.querySelectorAll('#pareto-input-table tbody tr');
        const items = [];

        rows.forEach(row => {
            const name = row.querySelector('.row-name').value.trim();
            const val = parseFloat(row.querySelector('.row-val').value);

            if (name && !isNaN(val) && val > 0) {
                items.push({ name, val });
            }
        });

        if (items.length === 0) {
            Toast.error('Lütfen en az bir adet geçerli eleman ismi ve pozitif sayısal değer girin.');
            return;
        }

        // Sort items in descending order of value
        items.sort((a, b) => b.val - a.val);

        // Calculate total sum
        const total = items.reduce((sum, item) => sum + item.val, 0);

        // Calculate cumulative values, percentages, and ABC classes
        let cumulativeSum = 0;
        let countA = 0, countB = 0, countC = 0;

        const processedItems = items.map((item, idx) => {
            cumulativeSum += item.val;
            const cumPercent = (cumulativeSum / total) * 100;
            
            // ABC Classification: A (up to 80%), B (up to 95%), C (above 95%)
            let abcClass = 'C';
            if (cumPercent <= 80.0001) {
                abcClass = 'A';
                countA++;
            } else if (cumPercent <= 95.0001) {
                abcClass = 'B';
                countB++;
            } else {
                abcClass = 'C';
                countC++;
            }

            return {
                rank: idx + 1,
                name: item.name,
                val: item.val,
                cumVal: cumulativeSum,
                cumPercent: cumPercent,
                abcClass: abcClass
            };
        });

        this.data = processedItems;

        // Update badges
        document.getElementById('pareto-count-a').textContent = `${countA} Eleman`;
        document.getElementById('pareto-count-b').textContent = `${countB} Eleman`;
        document.getElementById('pareto-count-c').textContent = `${countC} Eleman`;

        // Draw Chart
        const namesArray = processedItems.map(x => x.name);
        const valsArray = processedItems.map(x => x.val);
        const cumPercentsArray = processedItems.map(x => x.cumPercent);
        this.drawChart(namesArray, valsArray, cumPercentsArray);

        // Render Excel Preview Table
        this.renderPreviewTable(processedItems);
    },

    drawChart(items, values, cumulativePercents) {
        const canvas = document.getElementById('canvas-pareto-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255, 255, 255, 0.05)' : 'rgba(0, 0, 0, 0.05)';
        const barColor = '#3b82f6';
        const lineColor = '#ef4444';
        
        const padding = { top: 25, right: 45, bottom: 45, left: 45 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;
        
        const n = values.length;
        if (n === 0) return;
        
        const maxVal = Math.max(...values) * 1.1 || 10;
        
        // Draw grid lines and axes
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.fillStyle = textColor;
        ctx.font = '10px sans-serif';
        
        ctx.beginPath();
        ctx.moveTo(padding.left, padding.top);
        ctx.lineTo(padding.left, padding.top + height);
        ctx.lineTo(padding.left + width, padding.top + height);
        ctx.lineTo(padding.left + width, padding.top);
        ctx.stroke();
        
        // Left Y Axis (Values)
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';
        for (let i = 0; i <= 5; i++) {
            const yVal = (maxVal * i / 5).toFixed(0);
            const y = padding.top + height - (height * i / 5);
            ctx.fillText(yVal, padding.left - 8, y);
            
            if (i > 0) {
                ctx.beginPath();
                ctx.moveTo(padding.left, y);
                ctx.lineTo(padding.left + width, y);
                ctx.stroke();
            }
        }
        
        // Right Y Axis (Cumulative %)
        ctx.textAlign = 'left';
        for (let i = 0; i <= 5; i++) {
            const pct = i * 20;
            const y = padding.top + height - (height * i / 5);
            ctx.fillText(pct + '%', padding.left + width + 8, y);
        }
        
        // X Axis Bars & Labels
        const barWidth = (width / n) * 0.6;
        const gap = (width / n) * 0.4;
        
        for (let i = 0; i < n; i++) {
            const val = values[i];
            const barHeight = (val / maxVal) * height;
            const x = padding.left + (i * (barWidth + gap)) + gap/2;
            const y = padding.top + height - barHeight;
            
            ctx.fillStyle = barColor;
            ctx.beginPath();
            if (ctx.roundRect) {
                ctx.roundRect(x, y, barWidth, barHeight, [4, 4, 0, 0]);
            } else {
                ctx.rect(x, y, barWidth, barHeight);
            }
            ctx.fill();
            
            ctx.fillStyle = textColor;
            ctx.textAlign = 'center';
            ctx.textBaseline = 'top';
            
            // Truncate long labels
            let displayName = items[i];
            if (displayName.length > 10) {
                displayName = displayName.substring(0, 8) + '..';
            }
            ctx.fillText(displayName, x + barWidth/2, padding.top + height + 6);
        }
        
        // Draw Cumulative Line
        ctx.strokeStyle = lineColor;
        ctx.lineWidth = 2;
        ctx.beginPath();
        for (let i = 0; i < n; i++) {
            const pct = cumulativePercents[i];
            const x = padding.left + (i * (barWidth + gap)) + gap/2 + barWidth/2;
            const y = padding.top + height - (pct / 100) * height;
            if (i === 0) {
                ctx.moveTo(x, y);
            } else {
                ctx.lineTo(x, y);
            }
        }
        ctx.stroke();
        
        // Draw Cumulative Dots
        for (let i = 0; i < n; i++) {
            const pct = cumulativePercents[i];
            const x = padding.left + (i * (barWidth + gap)) + gap/2 + barWidth/2;
            const y = padding.top + height - (pct / 100) * height;
            
            ctx.fillStyle = lineColor;
            ctx.beginPath();
            ctx.arc(x, y, 4, 0, 2 * Math.PI);
            ctx.fill();
            
            ctx.fillStyle = textColor;
            ctx.textAlign = 'center';
            ctx.textBaseline = 'bottom';
            if (n <= 12) {
                ctx.fillText(pct.toFixed(0) + '%', x, y - 6);
            }
        }
        
        // Draw 80% threshold line
        const y80 = padding.top + height - (80 / 100) * height;
        ctx.strokeStyle = 'rgba(239, 68, 68, 0.4)';
        ctx.lineWidth = 1.2;
        ctx.setLineDash([5, 5]);
        ctx.beginPath();
        ctx.moveTo(padding.left, y80);
        ctx.lineTo(padding.left + width, y80);
        ctx.stroke();
        ctx.setLineDash([]);
        
        ctx.fillStyle = lineColor;
        ctx.font = 'bold 9px sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText('80% Eşik Çizgisi (Pareto Prensibi)', padding.left + 8, y80 - 4);
    },

    renderPreviewTable(items) {
        const table = document.getElementById('excel-preview-table-pareto');
        if (!table) return;
        table.innerHTML = '';

        // Row 1: Sheet Title
        const titleTr = document.createElement('tr');
        titleTr.innerHTML = `<td class="col-idx">1</td><td colspan="6" style="background:#1e293b; color:#fff; font-weight:bold; font-size:1.1rem; padding: 8px;">Pareto & ABC Analiz Raporu</td>`;
        table.appendChild(titleTr);

        // Row 2: Headers
        const headerTr = document.createElement('tr');
        headerTr.innerHTML = `
            <td class="col-idx">2</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Sıra (Rank)</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Eleman Adı</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Miktar / Maliyet</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Kümülatif Toplam</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Kümülatif %</td>
            <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">ABC Sınıfı</td>
        `;
        table.appendChild(headerTr);

        // Row 3..N+2: Data Rows
        items.forEach((item, index) => {
            const tr = document.createElement('tr');
            const rowNum = index + 3;

            // Formulate formulas
            let cumValFormula = `=C${rowNum}`;
            if (index > 0) {
                cumValFormula = `=D${rowNum-1}+C${rowNum}`;
            }

            const totalSumRange = `C$3:C$${items.length + 2}`;
            const cumPercentFormula = `=D${rowNum}/D$${items.length + 2}`;
            
            // English/Turkish formula translation based on current language preference
            const displayedCumVal = I18n.translateFormula(cumValFormula, AppState.currentLang);
            const displayedCumPercent = I18n.translateFormula(cumPercentFormula, AppState.currentLang);

            // ABC category formula template
            const abcFormula = `=IF(E${rowNum}<=0.8,"A",IF(E${rowNum}<=0.95,"B","C"))`;
            const displayedAbcFormula = I18n.translateFormula(abcFormula, AppState.currentLang);

            // Style class for badges
            let badgeStyle = '';
            if (item.abcClass === 'A') {
                badgeStyle = 'background: rgba(239,68,68,0.15); color: rgb(239,68,68); border: 1px solid rgb(239,68,68); border-radius: 4px; padding: 2px 6px; font-weight: bold;';
            } else if (item.abcClass === 'B') {
                badgeStyle = 'background: rgba(245,158,11,0.15); color: rgb(245,158,11); border: 1px solid rgb(245,158,11); border-radius: 4px; padding: 2px 6px; font-weight: bold;';
            } else {
                badgeStyle = 'background: rgba(16,185,129,0.15); color: rgb(16,185,129); border: 1px solid rgb(16,185,129); border-radius: 4px; padding: 2px 6px; font-weight: bold;';
            }

            tr.innerHTML = `
                <td class="col-idx">${rowNum}</td>
                <td>${item.rank}</td>
                <td>${item.name}</td>
                <td>${item.val}</td>
                <td class="excel-formula-val">${displayedCumVal}</td>
                <td class="excel-formula-val">${displayedCumPercent}</td>
                <td class="excel-formula-val" title="${displayedAbcFormula}"><span style="${badgeStyle}">${item.abcClass}</span></td>
            `;
            table.appendChild(tr);
        });
    },

    buildMatrix() {
        if (this.data.length === 0) return null;

        const matrix = [
            ["Pareto & ABC Analiz Raporu", "", "", "", "", ""],
            ["Sıra (Rank)", "Eleman Adı", "Miktar / Maliyet", "Kümülatif Toplam", "Kümülatif %", "ABC Sınıfı"]
        ];

        this.data.forEach((item, index) => {
            const rowNum = index + 3;

            let cumValFormula = `=C${rowNum}`;
            if (index > 0) {
                cumValFormula = `=D${rowNum-1}+C${rowNum}`;
            }

            const cumPercentFormula = `=D${rowNum}/D$${this.data.length + 2}`;
            const abcFormula = `=IF(E${rowNum}<=0.8,"A",IF(E${rowNum}<=0.95,"B","C"))`;

            matrix.push([
                item.rank,
                item.name,
                item.val,
                cumValFormula,
                cumPercentFormula,
                abcFormula
            ]);
        });

        return matrix;
    },

    copyToTsv() {
        const matrix = this.buildMatrix();
        if (!matrix) {
            Toast.error('Kopyalayacak veri bulunamadı. Lütfen önce analiz gerçekleştirin.');
            return;
        }

        let tsvContent = '';
        matrix.forEach(row => {
            const rowString = row.map(cell => {
                if (typeof cell === 'string' && cell.startsWith('=')) {
                    return I18n.translateFormula(cell, AppState.currentLang);
                }
                return cell;
            }).join('\t');
            tsvContent += rowString + '\n';
        });

        navigator.clipboard.writeText(tsvContent).then(() => {
            Toast.success("Analiz tablosu panoya kopyalandı! Excel'e gidip Ctrl + V yapabilirsiniz.");
        }).catch(err => {
            Toast.error("Kopyalama hatası: " + err);
        });
    },

    async downloadAsXlsx() {
        if (!AppState.isDesktop) {
            Toast.error("Bu özellik sadece masaüstü uygulamasında aktiftir.");
            return;
        }

        const matrix = this.buildMatrix();
        if (!matrix) {
            Toast.error('Dışa aktarılacak veri bulunamadı. Lütfen önce analiz gerçekleştirin.');
            return;
        }

        const filePath = await window.electronAPI.saveFile('pareto_abc_analizi.xlsx');
        if (filePath) {
            Toast.success("Excel dosyası hazırlanıyor...");
            const result = await window.electronAPI.writeFile(filePath, 'Pareto ABC Analizi', matrix, AppState.currentLang);
            if (result.success) {
                Toast.success("Excel dosyası başarıyla kaydedildi!");
            } else {
                Toast.error("Dosya kaydedilemedi: " + result.error);
            }
        }
    }
};
