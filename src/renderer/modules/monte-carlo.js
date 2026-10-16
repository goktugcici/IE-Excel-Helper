// IE-Excel Pro v3.6 — Monte Carlo Risk ve Belirsizlik Simülatörü
// Proje Süre Riski, Kâr/Zarar Belirsizliği ve Tedarik Emniyet Stoğu Simülasyonu

const MonteCarlo = {
    // 1. Durum ve Parametreler
    currentScenario: 'project', // 'project' | 'profit' | 'leadtime'
    iterations: 10000,
    targetThreshold: 45,

    // Proje Aktiviteleri (A, B, C...)
    projectTasks: [
        { id: 'T1', name: 'Gereksinim & Tasarım', min: 8, mode: 12, max: 18 },
        { id: 'T2', name: 'Satın Alma & Malzeme Tedariği', min: 10, mode: 15, max: 25 },
        { id: 'T3', name: 'Üretim & Montaj', min: 12, mode: 18, max: 28 },
        { id: 'T4', name: 'Kalite Kontrol & Test', min: 5, mode: 8, max: 14 }
    ],

    // Kâr / Zarar Parametreleri
    profitParams: {
        priceMean: 120,
        priceStd: 10,
        costMin: 65,
        costMax: 85,
        demandMin: 1500,
        demandMode: 2200,
        demandMax: 3200,
        fixedCost: 75000
    },

    // Tedarik Süresi & Stoksuzluk Parametreleri
    leadTimeParams: {
        demandMean: 50,
        demandStd: 8,
        leadMin: 4,
        leadMode: 7,
        leadMax: 14,
        currentRop: 420
    },

    // Simülasyon Sonuçları
    results: {
        samples: null, // Float64Array
        mean: 0,
        median: 0,
        stdDev: 0,
        min: 0,
        max: 0,
        p10: 0,
        p50: 0,
        p90: 0,
        p95: 0,
        probBelowTarget: 0,
        probAboveTarget: 0,
        bins: []
    },

    /**
     * Rastgele Sayı Üreteçleri
     */
    // Standart Normal Box-Muller
    randomNormal(mean, stdDev) {
        let u1 = 0, u2 = 0;
        while (u1 === 0) u1 = Math.random();
        while (u2 === 0) u2 = Math.random();
        const z0 = Math.sqrt(-2.0 * Math.log(u1)) * Math.cos(2.0 * Math.PI * u2);
        return mean + z0 * stdDev;
    },

    // Üçgensel Dağılım (Triangular: min, mode, max)
    randomTriangular(min, mode, max) {
        const u = Math.random();
        const f = (mode - min) / (max - min);
        if (u < f) {
            return min + Math.sqrt(u * (max - min) * (mode - min));
        } else {
            return max - Math.sqrt((1 - u) * (max - min) * (max - mode));
        }
    },

    // Düzgün Dağılım (Uniform: min, max)
    randomUniform(min, max) {
        return min + Math.random() * (max - min);
    },

    /**
     * Modülü Başlat
     */
    init() {
        this.bindEvents();
        this.renderTaskTable();
        this.runSimulation();
    },

    /**
     * Olay Dinleyicileri
     */
    bindEvents() {
        // Senaryo Değiştirici Butonlar
        document.querySelectorAll('.mc-scenario-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                document.querySelectorAll('.mc-scenario-btn').forEach(b => b.classList.remove('active'));
                btn.classList.add('active');
                this.currentScenario = btn.getAttribute('data-scenario');
                this.updateScenarioUI();
                this.runSimulation();
            });
        });

        // İterasyon Seçici
        const iterSelect = document.getElementById('mc-iterations-select');
        if (iterSelect) {
            iterSelect.addEventListener('change', (e) => {
                this.iterations = parseInt(e.target.value) || 10000;
                this.runSimulation();
            });
        }

        // Hedef Eşik Değeri
        const thresholdInput = document.getElementById('mc-target-threshold');
        if (thresholdInput) {
            thresholdInput.addEventListener('input', (e) => {
                const val = parseFloat(e.target.value);
                if (!isNaN(val)) {
                    this.targetThreshold = val;
                    this.calculateThresholdProbabilities();
                    this.renderKPIs();
                    this.drawCharts();
                }
            });
        }

        // Yeniden Simüle Et Butonu
        const btnRun = document.getElementById('btn-mc-run');
        if (btnRun) {
            btnRun.addEventListener('click', () => {
                this.runSimulation();
                showToast(`🎲 ${this.iterations.toLocaleString()} iterasyon başarıyla tamamlandı!`);
            });
        }

        // Görev Ekleme Butonu
        const btnAddTask = document.getElementById('btn-mc-add-task');
        if (btnAddTask) {
            btnAddTask.addEventListener('click', () => {
                const id = 'T' + (this.projectTasks.length + 1);
                this.projectTasks.push({ id, name: 'Yeni Aktivite', min: 5, mode: 10, max: 15 });
                this.renderTaskTable();
                this.runSimulation();
            });
        }

        // Rapor İndir Butonu
        const btnExportXlsx = document.getElementById('btn-mc-export-xlsx');
        if (btnExportXlsx) {
            btnExportXlsx.addEventListener('click', () => this.exportExcelReport());
        }
    },

    /**
     * Senaryo Arayüzünü Güncelle
     */
    updateScenarioUI() {
        const projectPane = document.getElementById('mc-pane-project');
        const profitPane = document.getElementById('mc-pane-profit');
        const leadtimePane = document.getElementById('mc-pane-leadtime');
        const thresholdLabel = document.getElementById('mc-threshold-label');

        if (projectPane) projectPane.classList.toggle('hidden', this.currentScenario !== 'project');
        if (profitPane) profitPane.classList.toggle('hidden', this.currentScenario !== 'profit');
        if (leadtimePane) leadtimePane.classList.toggle('hidden', this.currentScenario !== 'leadtime');

        if (thresholdLabel) {
            if (this.currentScenario === 'project') {
                thresholdLabel.textContent = 'Hedef Proje Süresi (Gün):';
                this.targetThreshold = 55;
            } else if (this.currentScenario === 'profit') {
                thresholdLabel.textContent = 'Eşik Kâr Hedefi (₺):';
                this.targetThreshold = 30000;
            } else {
                thresholdLabel.textContent = 'Mevcut ROP (Emniyet Seviyesi):';
                this.targetThreshold = 420;
            }
            const input = document.getElementById('mc-target-threshold');
            if (input) input.value = this.targetThreshold;
        }
    },

    /**
     * Proje Aktiviteleri Tablosunu Çiz
     */
    renderTaskTable() {
        const tbody = document.querySelector('#mc-tasks-table tbody');
        if (!tbody) return;

        tbody.innerHTML = '';
        this.projectTasks.forEach((task, index) => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td><input type="text" class="form-input form-input-sm" value="${task.name}" data-idx="${index}" data-field="name"></td>
                <td><input type="number" class="form-input form-input-sm" value="${task.min}" min="1" step="0.5" data-idx="${index}" data-field="min"></td>
                <td><input type="number" class="form-input form-input-sm" value="${task.mode}" min="1" step="0.5" data-idx="${index}" data-field="mode"></td>
                <td><input type="number" class="form-input form-input-sm" value="${task.max}" min="1" step="0.5" data-idx="${index}" data-field="max"></td>
                <td style="text-align: center;">
                    <button class="btn btn-secondary btn-icon-sm btn-del-task" data-idx="${index}" title="Sil" style="color: #ef4444;">✕</button>
                </td>
            `;
            tbody.appendChild(tr);
        });

        // Tablo içi input değişikliklerini dinle
        tbody.querySelectorAll('input').forEach(input => {
            input.addEventListener('change', (e) => {
                const idx = parseInt(e.target.getAttribute('data-idx'));
                const field = e.target.getAttribute('data-field');
                if (field === 'name') {
                    this.projectTasks[idx].name = e.target.value;
                } else {
                    const num = parseFloat(e.target.value) || 1;
                    this.projectTasks[idx][field] = num;
                }
                this.runSimulation();
            });
        });

        // Silme Butonları
        tbody.querySelectorAll('.btn-del-task').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(btn.getAttribute('data-idx'));
                if (this.projectTasks.length > 1) {
                    this.projectTasks.splice(idx, 1);
                    this.renderTaskTable();
                    this.runSimulation();
                } else {
                    showToast('En az bir aktivite bulunmalıdır!', true);
                }
            });
        });
    },

    /**
     * Ana Simülasyon Çalıştırıcı
     */
    runSimulation() {
        const N = this.iterations;
        const samples = new Float64Array(N);

        if (this.currentScenario === 'project') {
            for (let i = 0; i < N; i++) {
                let totalDays = 0;
                for (let t = 0; t < this.projectTasks.length; t++) {
                    const task = this.projectTasks[t];
                    totalDays += this.randomTriangular(task.min, task.mode, task.max);
                }
                samples[i] = totalDays;
            }
        } else if (this.currentScenario === 'profit') {
            const p = this.profitParams;
            for (let i = 0; i < N; i++) {
                const price = this.randomNormal(p.priceMean, p.priceStd);
                const cost = this.randomUniform(p.costMin, p.costMax);
                const demand = this.randomTriangular(p.demandMin, p.demandMode, p.demandMax);
                const profit = (price - cost) * demand - p.fixedCost;
                samples[i] = profit;
            }
        } else if (this.currentScenario === 'leadtime') {
            const lt = this.leadTimeParams;
            for (let i = 0; i < N; i++) {
                const lead = this.randomTriangular(lt.leadMin, lt.leadMode, lt.leadMax);
                let totalLeadDemand = 0;
                const roundedDays = Math.max(1, Math.round(lead));
                for (let d = 0; d < roundedDays; d++) {
                    totalLeadDemand += Math.max(0, this.randomNormal(lt.demandMean, lt.demandStd));
                }
                samples[i] = totalLeadDemand;
            }
        }

        // Sırala (Yüzdelikler için)
        samples.sort();
        this.results.samples = samples;

        // İstatistikleri Hesapla
        let sum = 0;
        for (let i = 0; i < N; i++) sum += samples[i];
        const mean = sum / N;

        let varSum = 0;
        for (let i = 0; i < N; i++) {
            const diff = samples[i] - mean;
            varSum += diff * diff;
        }
        const stdDev = Math.sqrt(varSum / N);

        this.results.mean = mean;
        this.results.stdDev = stdDev;
        this.results.min = samples[0];
        this.results.max = samples[N - 1];
        this.results.median = samples[Math.floor(N * 0.5)];
        this.results.p10 = samples[Math.floor(N * 0.1)];
        this.results.p50 = this.results.median;
        this.results.p90 = samples[Math.floor(N * 0.9)];
        this.results.p95 = samples[Math.floor(N * 0.95)];

        // Hedef Olasılıkları
        this.calculateThresholdProbabilities();

        // Histogram Kutularını (Bins) Oluştur (30 kutu)
        this.calculateBins(30);

        // Arayüzü Güncelle
        this.renderKPIs();
        this.drawCharts();
    },

    /**
     * Eşik Olasılıklarını Hesapla
     */
    calculateThresholdProbabilities() {
        const samples = this.results.samples;
        if (!samples) return;
        const N = samples.length;
        let countBelow = 0;
        for (let i = 0; i < N; i++) {
            if (samples[i] <= this.targetThreshold) countBelow++;
        }
        this.results.probBelowTarget = (countBelow / N) * 100;
        this.results.probAboveTarget = 100 - this.results.probBelowTarget;
    },

    /**
     * Histogram Bins Oluştur
     */
    calculateBins(binCount = 30) {
        const samples = this.results.samples;
        const min = this.results.min;
        const max = this.results.max;
        const binWidth = (max - min) / binCount;
        const bins = [];

        for (let b = 0; b < binCount; b++) {
            bins.push({
                x0: min + b * binWidth,
                x1: min + (b + 1) * binWidth,
                center: min + (b + 0.5) * binWidth,
                count: 0
            });
        }

        for (let i = 0; i < samples.length; i++) {
            const val = samples[i];
            let binIdx = Math.floor((val - min) / binWidth);
            if (binIdx >= binCount) binIdx = binCount - 1;
            if (binIdx < 0) binIdx = 0;
            bins[binIdx].count++;
        }

        this.results.bins = bins;
    },

    /**
     * KPI Kartlarını Doldur
     */
    renderKPIs() {
        const r = this.results;
        const isCur = this.currentScenario === 'profit';
        const unit = isCur ? ' ₺' : (this.currentScenario === 'project' ? ' Gün' : ' Adet');

        const elMean = document.getElementById('mc-kpi-mean');
        const elStd = document.getElementById('mc-kpi-std');
        const elP10 = document.getElementById('mc-kpi-p10');
        const elP50 = document.getElementById('mc-kpi-p50');
        const elP90 = document.getElementById('mc-kpi-p90');
        const elProb = document.getElementById('mc-kpi-target-prob');
        const elProbLabel = document.getElementById('mc-kpi-prob-label');

        if (elMean) elMean.textContent = r.mean.toLocaleString('tr-TR', { maximumFractionDigits: 1 }) + unit;
        if (elStd) elStd.textContent = '± ' + r.stdDev.toLocaleString('tr-TR', { maximumFractionDigits: 1 }) + unit;
        if (elP10) elP10.textContent = r.p10.toLocaleString('tr-TR', { maximumFractionDigits: 1 }) + unit;
        if (elP50) elP50.textContent = r.p50.toLocaleString('tr-TR', { maximumFractionDigits: 1 }) + unit;
        if (elP90) elP90.textContent = r.p90.toLocaleString('tr-TR', { maximumFractionDigits: 1 }) + unit;

        if (elProb) {
            const prob = this.currentScenario === 'profit' ? r.probAboveTarget : r.probBelowTarget;
            elProb.textContent = '%' + prob.toFixed(1);
            if (prob >= 80) {
                elProb.style.color = '#10b981';
            } else if (prob >= 50) {
                elProb.style.color = '#f59e0b';
            } else {
                elProb.style.color = '#ef4444';
            }
        }

        if (elProbLabel) {
            if (this.currentScenario === 'profit') {
                elProbLabel.textContent = `P(Kâr ≥ ${this.targetThreshold.toLocaleString('tr-TR')}₺):`;
            } else if (this.currentScenario === 'project') {
                elProbLabel.textContent = `P(Süre ≤ ${this.targetThreshold} Gün):`;
            } else {
                elProbLabel.textContent = `P(Talep ≤ ROP: ${this.targetThreshold}):`;
            }
        }
    },

    /**
     * Canvas Grafikleri Çiz (Histogram + S-Curve)
     */
    drawCharts() {
        this.drawHistogram();
        this.drawSCurve();
    },

    drawHistogram() {
        const canvas = document.getElementById('canvas-mc-histogram');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        const w = canvas.width;
        const h = canvas.height;
        ctx.clearRect(0, 0, w, h);

        const bins = this.results.bins;
        if (!bins || bins.length === 0) return;

        const maxCount = Math.max(...bins.map(b => b.count));
        const padding = { top: 30, right: 30, bottom: 40, left: 50 };
        const plotW = w - padding.left - padding.right;
        const plotH = h - padding.top - padding.bottom;

        // Grid lines
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.08)';
        ctx.lineWidth = 1;
        for (let i = 0; i <= 4; i++) {
            const y = padding.top + (plotH / 4) * i;
            ctx.beginPath();
            ctx.moveTo(padding.left, y);
            ctx.lineTo(w - padding.right, y);
            ctx.stroke();

            // Y-axis labels
            const val = Math.round(maxCount * (1 - i / 4));
            ctx.fillStyle = 'rgba(255, 255, 255, 0.4)';
            ctx.font = '10px sans-serif';
            ctx.textAlign = 'right';
            ctx.fillText(val, padding.left - 8, y + 3);
        }

        // Çubukları Çiz
        const binW = plotW / bins.length;
        bins.forEach((b, idx) => {
            const barH = (b.count / maxCount) * plotH;
            const x = padding.left + idx * binW;
            const y = padding.top + (plotH - barH);

            // Renklendirme (Hedef eşikten küçük veya büyük olmasına göre)
            const isBelow = b.center <= this.targetThreshold;
            const grad = ctx.createLinearGradient(0, y, 0, y + barH);
            if (isBelow) {
                grad.addColorStop(0, '#06b6d4');
                grad.addColorStop(1, '#0891b2');
            } else {
                grad.addColorStop(0, '#f59e0b');
                grad.addColorStop(1, '#d97706');
            }

            ctx.fillStyle = grad;
            ctx.fillRect(x + 1, y, binW - 2, barH);
        });

        // P10, P50 (Medyan), P90 Çizgileri
        const minX = this.results.min;
        const maxX = this.results.max;
        const rangeX = maxX - minX || 1;

        const drawMarker = (val, label, color, dashed = true) => {
            if (val < minX || val > maxX) return;
            const x = padding.left + ((val - minX) / rangeX) * plotW;
            ctx.save();
            ctx.strokeStyle = color;
            ctx.lineWidth = 2;
            if (dashed) ctx.setLineDash([4, 4]);
            ctx.beginPath();
            ctx.moveTo(x, padding.top);
            ctx.lineTo(x, h - padding.bottom);
            ctx.stroke();

            ctx.fillStyle = color;
            ctx.font = 'bold 10px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(label, x, padding.top - 8);
            ctx.restore();
        };

        drawMarker(this.results.p10, 'P10 (%10)', '#38bdf8');
        drawMarker(this.results.p50, 'Medyan (P50)', '#10b981', false);
        drawMarker(this.results.p90, 'P90 (%90)', '#a855f7');
        drawMarker(this.targetThreshold, '🎯 Hedef', '#ef4444', false);

        // X-axis label
        ctx.fillStyle = 'rgba(255, 255, 255, 0.7)';
        ctx.font = '11px sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText(this.results.min.toFixed(0), padding.left, h - 12);
        ctx.textAlign = 'right';
        ctx.fillText(this.results.max.toFixed(0), w - padding.right, h - 12);
        ctx.textAlign = 'center';
        ctx.fillText('Değer Dağılımı', w / 2, h - 12);
    },

    drawSCurve() {
        const canvas = document.getElementById('canvas-mc-cdf');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        const w = canvas.width;
        const h = canvas.height;
        ctx.clearRect(0, 0, w, h);

        const samples = this.results.samples;
        if (!samples || samples.length === 0) return;

        const padding = { top: 30, right: 30, bottom: 40, left: 50 };
        const plotW = w - padding.left - padding.right;
        const plotH = h - padding.top - padding.bottom;

        // Grid lines (0%, 25%, 50%, 75%, 100%)
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.08)';
        ctx.lineWidth = 1;
        for (let i = 0; i <= 4; i++) {
            const y = padding.top + (plotH / 4) * i;
            ctx.beginPath();
            ctx.moveTo(padding.left, y);
            ctx.lineTo(w - padding.right, y);
            ctx.stroke();

            const pct = 100 - i * 25;
            ctx.fillStyle = 'rgba(255, 255, 255, 0.4)';
            ctx.font = '10px sans-serif';
            ctx.textAlign = 'right';
            ctx.fillText('%' + pct, padding.left - 8, y + 3);
        }

        // S-Eğrisi (CDF) Çiz
        const minX = this.results.min;
        const maxX = this.results.max;
        const rangeX = maxX - minX || 1;
        const step = Math.max(1, Math.floor(samples.length / 200)); // 200 nokta

        ctx.save();
        ctx.strokeStyle = '#06b6d4';
        ctx.lineWidth = 3;
        ctx.beginPath();

        for (let i = 0; i < samples.length; i += step) {
            const x = padding.left + ((samples[i] - minX) / rangeX) * plotW;
            const y = padding.top + (1 - i / samples.length) * plotH;
            if (i === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        }
        ctx.stroke();
        ctx.restore();

        // Hedef Kesişim Noktası
        const targetX = padding.left + ((this.targetThreshold - minX) / rangeX) * plotW;
        const prob = (this.currentScenario === 'profit' ? this.results.probAboveTarget : this.results.probBelowTarget) / 100;
        const targetY = padding.top + (1 - (this.results.probBelowTarget / 100)) * plotH;

        if (targetX >= padding.left && targetX <= w - padding.right) {
            ctx.fillStyle = '#ef4444';
            ctx.beginPath();
            ctx.arc(targetX, targetY, 5, 0, Math.PI * 2);
            ctx.fill();

            ctx.strokeStyle = '#ef4444';
            ctx.setLineDash([3, 3]);
            ctx.beginPath();
            ctx.moveTo(targetX, targetY);
            ctx.lineTo(padding.left, targetY);
            ctx.stroke();
        }

        // X-axis min / max
        ctx.fillStyle = 'rgba(255, 255, 255, 0.7)';
        ctx.font = '11px sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText(this.results.min.toFixed(0), padding.left, h - 12);
        ctx.textAlign = 'right';
        ctx.fillText(this.results.max.toFixed(0), w - padding.right, h - 12);
        ctx.textAlign = 'center';
        ctx.fillText('Kümülatif Olasılık (S-Eğrisi)', w / 2, h - 12);
    },

    /**
     * Excel Raporu Dışa Aktarma
     */
    async exportExcelReport() {
        if (!window.electronAPI || !window.electronAPI.showSaveDialog) {
            showToast('Excel dışa aktarma yalnızca masaüstü sürümünde geçerlidir.', true);
            return;
        }

        const saveRes = await window.electronAPI.showSaveDialog({
            title: 'Monte Carlo Simülasyon Raporunu Kaydet',
            defaultPath: `Monte_Carlo_Simulasyon_${Date.now()}.xlsx`
        });

        if (saveRes.canceled || !saveRes.filePath) return;

        showToast('Monte Carlo Excel raporu oluşturuluyor...');
        const r = this.results;
        const N = Math.min(1000, r.samples.length); // İlk 1000 iterasyon tablosu

        const dataMatrix = [
            ['MONTE CARLO RİSK VE BELİRSİZLİK SİMÜLASYONU RAPORU', '', '', ''],
            ['Senaryo', this.currentScenario.toUpperCase(), 'İterasyon', this.iterations],
            ['KPI Göstergeleri', 'Değer', 'Açıklama', ''],
            ['Ortalama (Mean)', r.mean.toFixed(2), 'Beklenen Ortalama Değer', ''],
            ['Standart Sapma', r.stdDev.toFixed(2), 'Risk & Değişkenlik', ''],
            ['Minimum', r.min.toFixed(2), 'En Uç Sol Değer', ''],
            ['Maksimum', r.max.toFixed(2), 'En Uç Sağ Değer', ''],
            ['P10 (%10 İyimser)', r.p10.toFixed(2), '%10 İhtimalle bu değerin altında kalır', ''],
            ['Medyan (P50)', r.p50.toFixed(2), 'Merkezi Olasılık Değeri', ''],
            ['P90 (%90 Güvence)', r.p90.toFixed(2), '%90 İhtimalle bu sınır aşılmaz', ''],
            ['P95 (%95 Güvence)', r.p95.toFixed(2), '%95 İhtimalle bu sınır aşılmaz', ''],
            ['Hedef Değer', this.targetThreshold, 'Belirlenen Eşik Değer', ''],
            ['Hedef Altında Kalma Olasılığı', `%${r.probBelowTarget.toFixed(2)}`, 'P(X <= Hedef)', ''],
            ['Hedef Üstünde Olma Olasılığı', `%${r.probAboveTarget.toFixed(2)}`, 'P(X >= Hedef)', ''],
            ['', '', '', ''],
            ['İterasyon Örneklem Verileri (İlk 1000 Döngü)', '', '', ''],
            ['İterasyon No', 'Simüle Edilen Değer', 'Fark (Değer - Ortalama)', 'Z-Skoru']
        ];

        for (let i = 0; i < N; i++) {
            const val = r.samples[i];
            const diff = val - r.mean;
            const z = r.stdDev > 0 ? (diff / r.stdDev) : 0;
            dataMatrix.push([i + 1, Number(val.toFixed(2)), Number(diff.toFixed(2)), Number(z.toFixed(2))]);
        }

        const writeRes = await window.electronAPI.writeFile(saveRes.filePath, 'Monte Carlo', dataMatrix, AppState.currentLang);
        if (writeRes.success) {
            showToast('Monte Carlo Excel raporu başarıyla kaydedildi!');
        } else {
            showToast('Rapor yazma hatası: ' + writeRes.error, true);
        }
    }
};
