// IE-Excel Pro v2.0 — Chart Advisor Module (chart-advisor.js)
// Analyzes column data types, suggests chart types, and renders visual mini previews on canvas

const ChartAdvisor = {
    chartData: null,
    recommendations: [],
    activeChartType: null,

    init() {
        const suggestBtn = document.getElementById('btn-suggest-charts');
        if (suggestBtn) {
            suggestBtn.addEventListener('click', () => this.suggest());
        }

        const exportBtn = document.getElementById('btn-chart-export');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportChartData());
        }

        AppState.on('excelDataLoaded', () => this.populateColumnSelectors());
        AppState.on('excelDataCleared', () => this.resetAdvisor());
    },

    resetAdvisor() {
        this.chartData = null;
        this.recommendations = [];
        this.activeChartType = null;

        const xSelect = document.getElementById('chart-x-select');
        const ySelect = document.getElementById('chart-y-select');
        if (xSelect) xSelect.innerHTML = '<option value="">-- Excel Dosyası Yükleyin --</option>';
        if (ySelect) ySelect.innerHTML = '<option value="">-- Excel Dosyası Yükleyin --</option>';

        const badge = document.getElementById('chart-type-badge');
        if (badge) badge.textContent = "Mini Önizleme";

        const recList = document.getElementById('recommended-charts-list');
        if (recList) recList.innerHTML = '';

        const exportBtn = document.getElementById('btn-chart-export');
        if (exportBtn) exportBtn.classList.add('hidden');

        const tipText = document.getElementById('chart-advisor-tip-text');
        if (tipText) tipText.textContent = "Grafik önerileri almak için önce Excel bağlantı sekmesinden bir tablo yükleyin ve sayısal/kategorik sütunları seçin.";

        this.clearCanvas();
    },

    populateColumnSelectors() {
        const xSelect = document.getElementById('chart-x-select');
        const ySelect = document.getElementById('chart-y-select');
        if (!xSelect || !ySelect) return;

        if (!AppState.loadedExcelData) {
            this.resetAdvisor();
            return;
        }

        const activeSheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        if (!activeSheet || !activeSheet.rows || activeSheet.rows.length === 0) {
            this.resetAdvisor();
            return;
        }

        const headerRow = activeSheet.rows[0] || [];
        const colLetters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T'];

        let optionsHtml = '<option value="">-- Sütun Seçin --</option>';
        headerRow.forEach((val, idx) => {
            const label = val ? `${colLetters[idx] || ''} - ${val}` : `Sütun ${idx + 1} (${colLetters[idx] || ''})`;
            optionsHtml += `<option value="${idx}">${label}</option>`;
        });

        xSelect.innerHTML = optionsHtml;
        ySelect.innerHTML = optionsHtml;
    },

    suggest() {
        const lang = AppState.currentLang;
        if (!AppState.loadedExcelData) {
            Toast.error(lang === 'TR' ? "Lütfen önce Excel dosyasını yükleyin!" : "Please load an Excel file first!");
            return;
        }

        const xVal = document.getElementById('chart-x-select').value;
        const yVal = document.getElementById('chart-y-select').value;

        if (xVal === '' || yVal === '') {
            Toast.error(lang === 'TR' ? "Lütfen X ve Y eksenleri için sütunları seçin!" : "Please select columns for both X and Y axes!");
            return;
        }

        const xIdx = parseInt(xVal);
        const yIdx = parseInt(yVal);

        const activeSheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        const rows = activeSheet.rows;

        // Extract raw data (skip header row)
        const xData = [];
        const yData = [];
        let isXDate = true;
        let isXNumeric = true;

        for (let r = 1; r < rows.length; r++) {
            const rVal = rows[r];
            if (!rVal) continue;

            const xValRaw = rVal[xIdx];
            const yValRaw = rVal[yIdx];

            if (xValRaw !== undefined && xValRaw !== null && xValRaw !== '') {
                xData.push(xValRaw);
                // Simple date format checks
                if (typeof xValRaw === 'string') {
                    const clean = xValRaw.trim();
                    const isDateLike = clean.includes('.') || clean.includes('/') || clean.includes('-');
                    if (!isDateLike) isXDate = false;
                    if (isNaN(clean)) isXNumeric = false;
                } else if (xValRaw instanceof Date) {
                    // Date object
                } else if (typeof xValRaw === 'number') {
                    isXDate = false;
                } else {
                    isXDate = false;
                    isXNumeric = false;
                }
            }

            if (yValRaw !== undefined && yValRaw !== null && yValRaw !== '') {
                const numericY = Number(typeof yValRaw === 'string' ? yValRaw.replace(/[^0-9.-]/g, '') : yValRaw);
                yData.push(isNaN(numericY) ? 0 : numericY);
            }
        }

        if (xData.length === 0 || yData.length === 0) {
            Toast.error(lang === 'TR' ? "Seçilen sütunlarda yeterli veri yok!" : "Not enough data in the selected columns!");
            return;
        }

        // Run recommendations
        const uniqueX = new Set(xData).size;
        this.chartData = { x: xData, y: yData };
        this.recommendations = [];

        if (isXDate) {
            // Time series
            this.recommendations.push({
                type: 'line',
                name: lang === 'TR' ? 'Çizgi Grafik (Önerilen)' : 'Line Chart (Recommended)',
                tip: lang === 'TR' ? 'Zaman serisi ve trendleri göstermek için en ideal grafik türüdür.' : 'Ideal for showing trends and time series developments.'
            });
            this.recommendations.push({
                type: 'bar',
                name: lang === 'TR' ? 'Sütun Grafik' : 'Column Chart',
                tip: lang === 'TR' ? 'Dönemler arası değer farklarını karşılaştırmak için kullanılabilir.' : 'Can be used to compare differences between periods.'
            });
        } else if (isXNumeric) {
            // Numerical distribution
            this.recommendations.push({
                type: 'scatter',
                name: lang === 'TR' ? 'Dağılım Grafiği (Önerilen)' : 'Scatter Plot (Recommended)',
                tip: lang === 'TR' ? 'İki sayısal değişken arasındaki korelasyonu ve ilişkiyi gösterir.' : 'Displays correlation and relationship between two numerical variables.'
            });
            this.recommendations.push({
                type: 'line',
                name: lang === 'TR' ? 'Çizgi Grafik' : 'Line Chart',
                tip: lang === 'TR' ? 'Sıralı sayısal veriler için çizgi bağlantısı sunar.' : 'Offers line connection for ordered numerical values.'
            });
        } else {
            // Categorical data
            if (uniqueX <= 6) {
                this.recommendations.push({
                    type: 'pie',
                    name: lang === 'TR' ? 'Pasta Grafik (Önerilen)' : 'Pie Chart (Recommended)',
                    tip: lang === 'TR' ? 'Az sayıda kategorinin toplam içerisindeki yüzde paylarını gösterir.' : 'Displays percentage shares of small categories in the total.'
                });
                this.recommendations.push({
                    type: 'bar',
                    name: lang === 'TR' ? 'Sütun Grafik' : 'Column Chart',
                    tip: lang === 'TR' ? 'Kategoriler arası net büyüklük karşılaştırması sunar.' : 'Offers clear size comparison between categories.'
                });
            } else {
                this.recommendations.push({
                    type: 'bar',
                    name: lang === 'TR' ? 'Sütun Grafik (Önerilen)' : 'Column Chart (Recommended)',
                    tip: lang === 'TR' ? 'Çok sayıda kategoriyi net bir şekilde karşılaştırır.' : 'Clearly compares a large number of categories.'
                });
                this.recommendations.push({
                    type: 'line',
                    name: lang === 'TR' ? 'Çizgi Grafik' : 'Line Chart',
                    tip: lang === 'TR' ? 'Trend veya kategori akışını göstermede alternatif sunar.' : 'Offers an alternative to show trends or flows.'
                });
            }
        }

        // Render tabs
        this.renderRecommendationTabs();

        // Show export button
        const exportBtn = document.getElementById('btn-chart-export');
        if (exportBtn) exportBtn.classList.remove('hidden');

        Toast.success(lang === 'TR' ? "Grafik önerileri oluşturuldu!" : "Chart recommendations generated!");
    },

    renderRecommendationTabs() {
        const container = document.getElementById('recommended-charts-list');
        if (!container) return;

        container.innerHTML = this.recommendations.map((rec, idx) => `
            <button class="btn ${idx === 0 ? 'btn-primary' : 'btn-secondary'} chart-rec-tab-btn" data-type="${rec.type}" data-tip="${rec.tip}">
                ${rec.name}
            </button>
        `).join('');

        // Add event listeners to tabs
        const buttons = container.querySelectorAll('.chart-rec-tab-btn');
        buttons.forEach(btn => {
            btn.addEventListener('click', () => {
                buttons.forEach(b => {
                    b.classList.remove('btn-primary');
                    b.classList.add('btn-secondary');
                });
                btn.classList.add('btn-primary');
                btn.classList.remove('btn-secondary');

                const type = btn.getAttribute('data-type');
                const tip = btn.getAttribute('data-tip');

                this.selectChart(type, tip);
            });
        });

        // Trigger first recommendation select
        if (this.recommendations[0]) {
            this.selectChart(this.recommendations[0].type, this.recommendations[0].tip);
        }
    },

    selectChart(type, tip) {
        this.activeChartType = type;
        
        const badge = document.getElementById('chart-type-badge');
        if (badge) {
            const typesText = {
                bar: AppState.currentLang === 'TR' ? 'Sütun Grafik' : 'Column Chart',
                line: AppState.currentLang === 'TR' ? 'Çizgi Grafik' : 'Line Chart',
                pie: AppState.currentLang === 'TR' ? 'Pasta Grafik' : 'Pie Chart',
                scatter: AppState.currentLang === 'TR' ? 'Dağılım Grafiği' : 'Scatter Plot'
            };
            badge.textContent = typesText[type] || type;
        }

        const tipText = document.getElementById('chart-advisor-tip-text');
        if (tipText) tipText.textContent = tip;

        this.drawChart();
    },

    clearCanvas() {
        const canvas = document.getElementById('chart-preview-canvas');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);
    },

    drawChart() {
        const canvas = document.getElementById('chart-preview-canvas');
        if (!canvas || !this.chartData) return;

        const ctx = canvas.getContext('2d');
        const width = canvas.width;
        const height = canvas.height;

        ctx.clearRect(0, 0, width, height);

        const xData = this.chartData.x.slice(0, 10); // Limit to 10 points for preview
        const yData = this.chartData.y.slice(0, 10);

        const isDark = document.documentElement.getAttribute('data-theme') !== 'light';
        const textColor = isDark ? '#9ca3af' : '#64748b';
        const gridColor = isDark ? 'rgba(255,255,255,0.06)' : 'rgba(0,0,0,0.06)';

        ctx.font = '10px Outfit, sans-serif';

        if (this.activeChartType === 'pie') {
            // Draw Pie Chart
            const centerX = width / 2 - 50;
            const centerY = height / 2;
            const radius = Math.min(centerX, centerY) - 20;

            const total = yData.reduce((a, b) => a + b, 0);
            let startAngle = 0;
            const colors = ['#107c41', '#4facfe', '#00f2fe', '#a78bfa', '#ff9966', '#ff5e62', '#64748b', '#e2e8f0'];

            xData.forEach((label, idx) => {
                const val = yData[idx] || 0;
                const sliceAngle = total > 0 ? (val / total) * Math.PI * 2 : 0;

                // Draw Slice
                ctx.beginPath();
                ctx.moveTo(centerX, centerY);
                ctx.arc(centerX, centerY, radius, startAngle, startAngle + sliceAngle);
                ctx.closePath();
                ctx.fillStyle = colors[idx % colors.length];
                ctx.fill();

                // Draw Legend Item
                const legendX = width - 120;
                const legendY = 30 + idx * 18;

                ctx.fillStyle = colors[idx % colors.length];
                ctx.fillRect(legendX, legendY - 8, 10, 10);

                ctx.fillStyle = isDark ? '#f3f4f6' : '#1e293b';
                ctx.fillText(`${label} (${total > 0 ? Math.round(val/total*100) : 0}%)`, legendX + 16, legendY);

                startAngle += sliceAngle;
            });
        } else {
            // Cartesian Chart (Bar, Line, Scatter)
            const paddingLeft = 50;
            const paddingRight = 20;
            const paddingTop = 20;
            const paddingBottom = 40;

            const plotWidth = width - paddingLeft - paddingRight;
            const plotHeight = height - paddingTop - paddingBottom;

            const minY = 0;
            const maxY = Math.max(...yData, 10) * 1.1;

            // Draw grid and axis
            ctx.strokeStyle = gridColor;
            ctx.lineWidth = 1;

            // Horizontal gridlines
            for (let i = 0; i <= 4; i++) {
                const y = paddingTop + plotHeight * (1 - i / 4);
                ctx.beginPath();
                ctx.moveTo(paddingLeft, y);
                ctx.lineTo(width - paddingRight, y);
                ctx.stroke();

                // Y label
                ctx.fillStyle = textColor;
                const labelVal = minY + (maxY - minY) * (i / 4);
                ctx.fillText(Math.round(labelVal), paddingLeft - 35, y + 4);
            }

            // Draw Bar
            if (this.activeChartType === 'bar') {
                const barSpacing = plotWidth / xData.length;
                const barWidth = barSpacing * 0.6;

                xData.forEach((label, idx) => {
                    const val = yData[idx] || 0;
                    const valHeight = plotHeight * (val / maxY);
                    const x = paddingLeft + idx * barSpacing + (barSpacing - barWidth) / 2;
                    const y = height - paddingBottom - valHeight;

                    // Draw single bar
                    ctx.fillStyle = '#107c41'; // Excel Green
                    ctx.fillRect(x, y, barWidth, valHeight);

                    // X labels
                    ctx.fillStyle = textColor;
                    ctx.save();
                    ctx.translate(x + barWidth / 2, height - paddingBottom + 12);
                    ctx.textAlign = 'center';
                    ctx.fillText(label, 0, 0);
                    ctx.restore();
                });
            } else if (this.activeChartType === 'line') {
                const spacingX = plotWidth / (xData.length - 1 || 1);
                
                // Plot line path
                ctx.beginPath();
                ctx.strokeStyle = '#4facfe'; // Accent Blue
                ctx.lineWidth = 2.5;

                xData.forEach((label, idx) => {
                    const val = yData[idx] || 0;
                    const x = paddingLeft + idx * spacingX;
                    const y = paddingTop + plotHeight * (1 - val / maxY);

                    if (idx === 0) {
                        ctx.moveTo(x, y);
                    } else {
                        ctx.lineTo(x, y);
                    }
                });
                ctx.stroke();

                // Draw data points & labels
                xData.forEach((label, idx) => {
                    const val = yData[idx] || 0;
                    const x = paddingLeft + idx * spacingX;
                    const y = paddingTop + plotHeight * (1 - val / maxY);

                    ctx.beginPath();
                    ctx.arc(x, y, 4, 0, Math.PI * 2);
                    ctx.fillStyle = '#ffffff';
                    ctx.strokeStyle = '#4facfe';
                    ctx.lineWidth = 2;
                    ctx.fill();
                    ctx.stroke();

                    // X Labels
                    ctx.fillStyle = textColor;
                    ctx.save();
                    ctx.translate(x, height - paddingBottom + 12);
                    ctx.textAlign = 'center';
                    ctx.fillText(label, 0, 0);
                    ctx.restore();
                });
            } else if (this.activeChartType === 'scatter') {
                const maxLabel = Math.max(...xData.map(val => isNaN(val) ? 0 : Number(val)), 10);
                
                xData.forEach((label, idx) => {
                    const val = yData[idx] || 0;
                    // For scatter plot, scale X index since X is also numerical
                    const xValNum = isNaN(label) ? idx : Number(label);
                    const x = paddingLeft + plotWidth * (maxLabel > 0 ? (xValNum / maxLabel) : 0.5);
                    const y = paddingTop + plotHeight * (1 - val / maxY);

                    ctx.beginPath();
                    ctx.arc(x, y, 5, 0, Math.PI * 2);
                    ctx.fillStyle = '#ff9966';
                    ctx.strokeStyle = '#ff5e62';
                    ctx.lineWidth = 1.5;
                    ctx.fill();
                    ctx.stroke();

                    // X Labels
                    ctx.fillStyle = textColor;
                    ctx.fillText(label, x - 10, height - paddingBottom + 12);
                });
            }
        }
    },

    async exportChartData() {
        const lang = AppState.currentLang;
        if (!this.chartData) return;

        if (!window.electronAPI) {
            Toast.error(I18n.getText('toastDesktopOnly', lang));
            return;
        }

        try {
            const defaultName = "grafik_verisi.xlsx";
            const filePath = await window.electronAPI.saveFile(defaultName);
            if (!filePath) return;

            // Generate a nice spreadsheet representation
            const headerX = document.getElementById('chart-x-select').options[document.getElementById('chart-x-select').selectedIndex].text;
            const headerY = document.getElementById('chart-y-select').options[document.getElementById('chart-y-select').selectedIndex].text;

            const dataMatrix = [
                ["Grafik Verisi Analiz Raporu"],
                ["IE-Excel Pro Grafik Motoru Tarafından Oluşturulmuştur. Önerilen Tip: " + (this.activeChartType ? this.activeChartType.toUpperCase() : "GRAFİK")],
                [],
                [headerX.split(' - ')[1] || "Kategori / Zaman", headerY.split(' - ')[1] || "Değer"]
            ];

            this.chartData.x.forEach((val, idx) => {
                dataMatrix.push([val, this.chartData.y[idx]]);
            });

            Toast.info(lang === 'TR' ? "Excel dosyası yazılıyor..." : "Writing Excel file...");
            const response = await window.electronAPI.writeFile(
                filePath,
                "Grafik Veri Seti",
                dataMatrix,
                lang
            );

            if (response && response.success) {
                Toast.success(I18n.getText('toastDownloaded', lang));
            } else {
                Toast.error((lang === 'TR' ? "Dosya yazma hatası: " : "File write error: ") + response.error);
            }
        } catch (error) {
            Toast.error((lang === 'TR' ? "Hata: " : "Error: ") + error.message);
        }
    }
};

window.ChartAdvisor = ChartAdvisor;
