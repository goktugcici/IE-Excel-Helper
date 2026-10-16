// IE-Excel Pro v2.0 — Proses Yetenek Analizörü (Cp/Cpk) Modülü
const CapabilityAnalyst = {
    data: [],
    stats: null,

    init() {
        const analyzeBtn = document.getElementById('btn-capability-analyze');
        if (analyzeBtn) {
            analyzeBtn.addEventListener('click', () => this.analyze());
        }

        const sampleBtn = document.getElementById('btn-capability-sample');
        if (sampleBtn) {
            sampleBtn.addEventListener('click', () => this.loadSampleData());
        }

        const clearBtn = document.getElementById('btn-capability-clear');
        if (clearBtn) {
            clearBtn.addEventListener('click', () => this.clear());
        }

        const copyBtn = document.getElementById('btn-capability-copy');
        if (copyBtn) {
            copyBtn.addEventListener('click', () => this.copyToClipboard());
        }

        const downloadXlsxBtn = document.getElementById('btn-capability-download-xlsx');
        if (downloadXlsxBtn) {
            downloadXlsxBtn.addEventListener('click', () => this.downloadAsXlsx());
        }

        // Excel'den eşleştirerek veri çekme butonu
        const importExcelBtn = document.getElementById('btn-capability-import-excel');
        if (importExcelBtn) {
            importExcelBtn.addEventListener('click', () => this.openMappingModal());
        }

        this.clear();
    },

    clear() {
        document.getElementById('cap-lsl').value = '9.80';
        document.getElementById('cap-usl').value = '10.20';
        document.getElementById('cap-target').value = '10.00';
        document.getElementById('cap-raw-data').value = '';

        // Reset display values
        document.getElementById('cap-val-cp').textContent = '0.00';
        document.getElementById('cap-val-cpk').textContent = '0.00';
        document.getElementById('cap-val-sigma').textContent = '0.00';

        document.getElementById('cap-res-mean').textContent = '-';
        document.getElementById('cap-res-std').textContent = '-';
        document.getElementById('cap-res-z').textContent = '-';
        document.getElementById('cap-res-ppm').textContent = '-';

        // Clear canvas
        const canvas = document.getElementById('canvas-capability-chart');
        if (canvas) {
            const ctx = canvas.getContext('2d');
            ctx.clearRect(0, 0, canvas.width, canvas.height);
        }

        // Clear preview table
        const previewTable = document.getElementById('excel-preview-table-capability');
        if (previewTable) previewTable.innerHTML = '';

        this.data = [];
        this.stats = null;
    },

    loadSampleData() {
        document.getElementById('cap-lsl').value = '9.80';
        document.getElementById('cap-usl').value = '10.20';
        document.getElementById('cap-target').value = '10.00';

        // 30 adet normal dağılıma yakın örnek ölçüm verisi
        const samples = [
            10.02, 10.05, 9.98, 10.01, 10.04, 9.97, 10.03, 10.06, 9.99, 10.02,
            10.01, 10.03, 9.96, 10.02, 10.05, 9.98, 10.04, 10.07, 10.00, 10.03,
            9.99, 10.01, 9.94, 10.00, 10.03, 9.97, 10.02, 10.05, 9.98, 10.01
        ];

        document.getElementById('cap-raw-data').value = samples.join(', ');
        this.analyze();
    },

    // Standart Normal Dağılım CDF (Z-skoru integral yaklaşımı)
    stdNormalCDF(z) {
        const t = 1 / (1 + 0.2316419 * Math.abs(z));
        const a1 = 0.254829592;
        const a2 = -0.284496736;
        const a3 = 1.421413741;
        const a4 = -1.453152027;
        const a5 = 1.061405429;
        const erf = 1 - ((((a5 * t + a4) * t + a3) * t + a2) * t + a1) * t * Math.exp(-0.5 * z * z);
        const val = 0.5 * (1 + (z < 0 ? -erf : erf));
        return val;
    },

    analyze() {
        const lsl = parseFloat(document.getElementById('cap-lsl').value);
        const usl = parseFloat(document.getElementById('cap-usl').value);
        const target = parseFloat(document.getElementById('cap-target').value);
        const rawText = document.getElementById('cap-raw-data').value;

        if (isNaN(lsl) || isNaN(usl) || isNaN(target)) {
            Toast.error('Lütfen geçerli limit ve hedef değerleri giriniz.');
            return;
        }

        if (lsl >= usl) {
            Toast.error('Alt limit (LSL) üst limitten (USL) küçük olmalıdır.');
            return;
        }

        // Ham veriyi ayrıştır
        const values = rawText
            .replace(/[\r\n\t]/g, ' ')
            .replace(/,/g, ' ')
            .split(' ')
            .map(x => parseFloat(x))
            .filter(x => !isNaN(x));

        if (values.length < 5) {
            Toast.error('Analiz yapabilmek için lütfen en az 5 adet ölçüm değeri giriniz.');
            return;
        }



        this.data = values;

        // İstatistikleri hesapla
        const n = values.length;
        const mean = values.reduce((s, x) => s + x, 0) / n;
        
        // Örnek standart sapması (n - 1)
        const variance = values.reduce((s, x) => s + Math.pow(x - mean, 2), 0) / (n - 1);
        const stdDev = Math.sqrt(variance);

        if (stdDev === 0) {
            Toast.error('Verilerin standart sapması 0 olamaz (tüm değerler aynı).');
            return;
        }

        // Cp ve Cpk
        const cp = (usl - lsl) / (6 * stdDev);
        const cpu = (usl - mean) / (3 * stdDev);
        const cpl = (mean - lsl) / (3 * stdDev);
        const cpk = Math.min(cpu, cpl);

        // Z Skoru ve PPM
        const zScore = Math.min((usl - mean) / stdDev, (mean - lsl) / stdDev);
        
        // PPM hesaplama (Normal Dağılım olasılık yaklaşımı)
        const pUpper = 1 - this.stdNormalCDF((usl - mean) / stdDev);
        const pLower = this.stdNormalCDF((lsl - mean) / stdDev);
        const pTotal = pUpper + pLower;
        const ppm = Math.round(pTotal * 1000000);

        // Six Sigma Seviyesi (1.5 shift ile)
        const sigmaLevel = zScore + 1.5;

        this.stats = {
            n, mean, stdDev, cp, cpk, zScore, ppm, sigmaLevel, lsl, usl, target
        };

        // UI Güncelle
        document.getElementById('cap-val-cp').textContent = cp.toFixed(2);
        document.getElementById('cap-val-cpk').textContent = cpk.toFixed(2);
        document.getElementById('cap-val-sigma').textContent = sigmaLevel.toFixed(2);

        document.getElementById('cap-res-mean').textContent = mean.toFixed(4);
        document.getElementById('cap-res-std').textContent = stdDev.toFixed(4);
        document.getElementById('cap-res-z').textContent = zScore.toFixed(2);
        document.getElementById('cap-res-ppm').textContent = ppm.toLocaleString();

        // Grafik çiz
        this.drawChart();

        // Excel Önizlemesi Render Et
        this.renderPreviewTable();
    },

    drawChart() {
        const canvas = document.getElementById('canvas-capability-chart');
        if (!canvas || !this.stats) return;
        const ctx = canvas.getContext('2d');
        
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255, 255, 255, 0.05)' : 'rgba(0, 0, 0, 0.05)';
        
        const padding = { top: 20, right: 30, bottom: 40, left: 45 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        const { mean, stdDev, lsl, usl, target } = this.stats;

        // X sınırlarını belirle (Ortalama etrafında +- 4 standart sapma)
        const minX = Math.min(mean - 4 * stdDev, lsl - 0.5 * stdDev);
        const maxX = Math.max(mean + 4 * stdDev, usl + 0.5 * stdDev);
        const rangeX = maxX - minX;

        // Bins (Histogram çubukları)
        const numBins = Math.max(8, Math.ceil(Math.sqrt(this.data.length)));
        const binWidth = (Math.max(...this.data) - Math.min(...this.data)) / numBins || 0.01;
        const bins = Array(numBins).fill(0);
        const dataMin = Math.min(...this.data);

        this.data.forEach(val => {
            let binIdx = Math.floor((val - dataMin) / binWidth);
            if (binIdx >= numBins) binIdx = numBins - 1;
            bins[binIdx]++;
        });

        const maxFreq = Math.max(...bins) || 1;

        // X Koordinatı Dönüştürücü
        const getXPixel = (val) => {
            return padding.left + ((val - minX) / rangeX) * width;
        };

        // Y Koordinatı Dönüştürücü
        const getYPixel = (val, maxSourceVal) => {
            return padding.top + height - (val / maxSourceVal) * height;
        };

        // 1. Grid Çizimi
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.fillStyle = textColor;
        ctx.font = '10px sans-serif';

        // X Ekseni etiketleri
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        for (let i = 0; i <= 5; i++) {
            const val = minX + (rangeX * i) / 5;
            const x = getXPixel(val);
            ctx.fillText(val.toFixed(2), x, padding.top + height + 6);
            
            ctx.beginPath();
            ctx.moveTo(x, padding.top);
            ctx.lineTo(x, padding.top + height);
            ctx.stroke();
        }

        // Y Ekseni (Frekans)
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';
        for (let i = 0; i <= 4; i++) {
            const freq = (maxFreq * i / 4).toFixed(0);
            const y = getYPixel(freq, maxFreq);
            ctx.fillText(freq, padding.left - 8, y);
        }

        ctx.beginPath();
        ctx.rect(padding.left, padding.top, width, height);
        ctx.stroke();

        // 2. Histogram Çubuklarını Çiz
        ctx.fillStyle = 'rgba(0, 242, 254, 0.15)';
        ctx.strokeStyle = 'rgba(0, 242, 254, 0.4)';
        ctx.lineWidth = 1;

        for (let i = 0; i < numBins; i++) {
            const binMin = dataMin + i * binWidth;
            const binMax = binMin + binWidth;
            
            const x = getXPixel(binMin);
            const w = getXPixel(binMax) - x;
            const h = (bins[i] / maxFreq) * height;
            const y = padding.top + height - h;

            ctx.fillRect(x, y, w, h);
            ctx.beginPath();
            ctx.rect(x, y, w, h);
            ctx.stroke();
        }

        // 3. Teorik Normal Dağılım Eğrisini (Bell Curve) Çiz
        // Normal PDF formülü
        const normalPDF = (x, mu, sigma) => {
            const exponent = Math.exp(-Math.pow(x - mu, 2) / (2 * Math.pow(sigma, 2)));
            return (1 / (sigma * Math.sqrt(2 * Math.PI))) * exponent;
        };

        // Histogram alanıyla ölçeklendirilmiş PDF
        // Çubuk alanlarının toplamı: N * binWidth. Dolayısıyla normal dağılım eğrisi yüksekliğini frekansa eşitlemek için ölçek katsayısı
        const scaleFactor = this.data.length * binWidth;

        ctx.strokeStyle = '#10b981'; // Yeşil Eğri
        ctx.lineWidth = 2.5;
        ctx.beginPath();

        const steps = 100;
        let maxCurveVal = 0;

        // Önce maksimum teorik yüksekliği bulalım
        for (let i = 0; i <= steps; i++) {
            const val = minX + (rangeX * i) / steps;
            const pdfVal = normalPDF(val, mean, stdDev) * scaleFactor;
            if (pdfVal > maxCurveVal) maxCurveVal = pdfVal;
        }

        // Çizimi gerçekleştirelim
        // Normal eğrinin yüksekliğini Histogram çubuklarının yüksekliğiyle görsel olarak orantılamak için
        const displayFactor = maxFreq / maxCurveVal;

        for (let i = 0; i <= steps; i++) {
            const val = minX + (rangeX * i) / steps;
            const pdfVal = normalPDF(val, mean, stdDev) * scaleFactor * displayFactor;
            const x = getXPixel(val);
            const y = getYPixel(pdfVal, maxFreq);

            if (i === 0) {
                ctx.moveTo(x, y);
            } else {
                ctx.lineTo(x, y);
            }
        }
        ctx.stroke();

        // 4. LSL, USL ve Target Dikey Limit Çizgilerini Çiz
        ctx.lineWidth = 1.5;

        // LSL (Kırmızı kesikli)
        if (lsl >= minX && lsl <= maxX) {
            const xLsl = getXPixel(lsl);
            ctx.strokeStyle = '#ef4444';
            ctx.setLineDash([4, 4]);
            ctx.beginPath();
            ctx.moveTo(xLsl, padding.top);
            ctx.lineTo(xLsl, padding.top + height);
            ctx.stroke();
            ctx.setLineDash([]);
            
            ctx.fillStyle = '#ef4444';
            ctx.font = 'bold 9px sans-serif';
            ctx.textAlign = 'right';
            ctx.fillText('LSL', xLsl - 4, padding.top + 10);
        }

        // USL (Kırmızı kesikli)
        if (usl >= minX && usl <= maxX) {
            const xUsl = getXPixel(usl);
            ctx.strokeStyle = '#ef4444';
            ctx.setLineDash([4, 4]);
            ctx.beginPath();
            ctx.moveTo(xUsl, padding.top);
            ctx.lineTo(xUsl, padding.top + height);
            ctx.stroke();
            ctx.setLineDash([]);
            
            ctx.fillStyle = '#ef4444';
            ctx.font = 'bold 9px sans-serif';
            ctx.textAlign = 'left';
            ctx.fillText('USL', xUsl + 4, padding.top + 10);
        }

        // Ortalama (Yeşil düz çizgi)
        const xMean = getXPixel(mean);
        ctx.strokeStyle = '#10b981';
        ctx.beginPath();
        ctx.moveTo(xMean, padding.top);
        ctx.lineTo(xMean, padding.top + height);
        ctx.stroke();

        ctx.fillStyle = '#10b981';
        ctx.font = 'bold 9px sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText('Ortalama', xMean, padding.top + 10);
    },

    renderPreviewTable() {
        const table = document.getElementById('excel-preview-table-capability');
        if (!table || !this.stats) return;
        table.innerHTML = '';

        // Row 1: Title
        const titleTr = document.createElement('tr');
        titleTr.innerHTML = `<td class="col-idx">1</td><td colspan="5" style="background:#1e293b; color:#fff; font-weight:bold; font-size:1.1rem; padding: 8px;">Proses Yetenek Analiz Raporu (Cp/Cpk)</td>`;
        table.appendChild(titleTr);

        const n = this.data.length || 30;
        const dataEndRow = 10 + n;

        const items = [
            { label: 'Gözlem Sayısı (N)', val: this.stats.n, formula: `=COUNT(B11:B${dataEndRow})` },
            { label: 'Alt Tolerans Limiti (LSL)', val: this.stats.lsl, formula: String(this.stats.lsl) },
            { label: 'Üst Tolerans Limiti (USL)', val: this.stats.usl, formula: String(this.stats.usl) },
            { label: 'Hedef Değer (Target)', val: this.stats.target, formula: String(this.stats.target) },
            { label: 'Ortalama (Mean)', val: this.stats.mean.toFixed(4), formula: `=AVERAGE(B11:B${dataEndRow})` },
            { label: 'Standart Sapma (Std Dev)', val: this.stats.stdDev.toFixed(4), formula: `=STDEV.S(B11:B${dataEndRow})` },
            { label: 'Cp İndeksi', val: this.stats.cp.toFixed(2), formula: '=(E3-E2)/(6*B4)' },
            { label: 'Cpk İndeksi', val: this.stats.cpk.toFixed(2), formula: '=MIN((E3-B3)/(3*B4), (B3-E2)/(3*B4))' },
            { label: 'Sigma Seviyesi', val: this.stats.sigmaLevel.toFixed(2), formula: '=MIN(E3-B3, B3-E2)/B4+1.5' },
            { label: 'PPM (Milyonda Hata)', val: this.stats.ppm.toLocaleString(), formula: '=(1-NORM.S.DIST(MIN(E3-B3, B3-E2)/B4, TRUE))*1000000' }
        ];

        items.forEach((item, idx) => {
            const tr = document.createElement('tr');
            const rowNum = idx + 2;

            const formulaTr = I18n.translateFormula(item.formula, AppState.currentLang);

            tr.innerHTML = `
                <td class="col-idx">${rowNum}</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937; width:220px;">${item.label}</td>
                <td style="text-align:right; font-weight:600; width:120px;">${item.val}</td>
                <td class="excel-formula-val">${formulaTr}</td>
                <td colspan="2" style="color:var(--text-secondary); font-size:0.75rem;">Yetenek raporu parametresi</td>
            `;
            table.appendChild(tr);
        });
    },

    buildMatrix() {
        if (!this.stats) return null;

        const n = this.data.length || 1;
        const dataEndRow = 10 + n;

        // Excel formatına yazma matrisi
        const matrix = [
            ["Proses Yetenek Analiz Raporu (Cp/Cpk)", "", "", "", ""],
            ["Gözlem Sayısı (N)", this.stats.n, `=COUNT(B11:B${dataEndRow})`, "Alt Limit (LSL)", this.stats.lsl],
            ["Ortalama (Mean)", this.stats.mean, `=AVERAGE(B11:B${dataEndRow})`, "Üst Limit (USL)", this.stats.usl],
            ["Standart Sapma (Std Dev)", this.stats.stdDev, `=STDEV.S(B11:B${dataEndRow})`, "Hedef (Target)", this.stats.target],
            ["Cp İndeksi", this.stats.cp, "=(E3-E2)/(6*B4)", "Pp İndeksi", `=(E3-E2)/(6*STDEV.P(B11:B${dataEndRow}))`],
            ["Cpk İndeksi", this.stats.cpk, "=MIN((E3-B3)/(3*B4),(B3-E2)/(3*B4))", "Z Skoru", "=MIN(E3-B3,B3-E2)/B4"],
            ["PPM (Milyonda Hata)", this.stats.ppm, "=(1-NORM.S.DIST(MIN(E3-B3,B3-E2)/B4,TRUE))*1000000", "Sigma Seviyesi", "=MIN(E3-B3,B3-E2)/B4+1.5"],
            ["", "", "", "", ""],
            ["Ölçüm Verileri", "", "", "", ""],
            ["Örnek No", "Ölçüm Değeri", "Tolerans Durumu", "", ""]
        ];

        // Gerçek kullanıcı ölçüm verilerini satır satır ekle
        this.data.forEach((val, i) => {
            const rowNum = 11 + i;
            matrix.push([
                i + 1,
                val,
                `=IF(AND(B${rowNum}>=E$2,B${rowNum}<=E$3),"Uygun","Hatalı")`,
                "",
                ""
            ]);
        });

        return matrix;
    },

    copyToClipboard() {
        const matrix = this.buildMatrix();
        if (!matrix) {
            Toast.error('Kopyalanacak veri bulunamadı. Lütfen önce analiz gerçekleştirin.');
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
            Toast.success("Yetenek analiz tablosu kopyalandı! Excel'e gidip Ctrl + V ile yapıştırabilirsiniz.");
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
            Toast.error('İndirilecek veri bulunamadı. Lütfen önce analiz gerçekleştirin.');
            return;
        }

        const filePath = await window.electronAPI.saveFile('proses_yetenek_raporu.xlsx');
        if (filePath) {
            Toast.success("Excel raporu hazırlanıyor...");
            const result = await window.electronAPI.writeFile(filePath, 'Proses Yetenek Raporu', matrix, AppState.currentLang);
            if (result.success) {
                Toast.success("Proses Yetenek Raporu başarıyla indirildi!");
            } else {
                Toast.error("Dosya oluşturulamadı: " + result.error);
            }
        }
    },

    // Excel'den veri eşleme modalı
    openMappingModal() {
        if (!AppState.loadedExcelData) {
            Toast.error('Lütfen önce "Excel Bağlantı & Veri" sekmesinden bir Excel dosyası yükleyin.');
            return;
        }

        // Excel sheet sütunlarını oku ve modalı göster
        const sheet = AppState.loadedExcelData.sheets[AppState.activeSheetIndex];
        if (!sheet || sheet.rows.length === 0) {
            Toast.error('Seçili sayfada veri bulunamadı.');
            return;
        }

        const modal = document.getElementById('mapping-modal');
        const container = document.getElementById('modal-fields-container');
        if (!modal || !container) return;

        container.innerHTML = '';

        // İlk satırı sütun başlıkları olarak varsay
        const headers = sheet.rows[0];
        
        let selectHtml = '<select id="map-select-column" class="form-input">';
        headers.forEach((h, idx) => {
            const colLetter = String.fromCharCode(65 + idx);
            selectHtml += `<option value="${idx}">${colLetter}: ${h || '(Boş Hücre)'}</option>`;
        });
        selectHtml += '</select>';

        container.innerHTML = `
            <div class="form-group">
                <label for="map-select-column">Yetenek Analizi Ölçüm Verisi Sütunu:</label>
                ${selectHtml}
            </div>
            <div style="font-size: 0.8rem; color: var(--text-secondary); margin-top: 10px;">
                Seçtiğiniz sütundaki tüm sayısal veriler (ilk satır başlık kabul edilerek) otomatik olarak ham veri alanına aktarılacaktır.
            </div>
        `;

        // Apply mapping button event
        const applyBtn = document.getElementById('btn-apply-mapping');
        
        const applyHandler = () => {
            const colIdx = parseInt(document.getElementById('map-select-column').value);
            const values = [];

            // Satır 2'den başlayarak verileri oku
            for (let r = 1; r < sheet.rows.length; r++) {
                const val = parseFloat(sheet.rows[r][colIdx]);
                if (!isNaN(val)) {
                    values.push(val);
                }
            }

            if (values.length === 0) {
                Toast.error('Seçilen sütunda geçerli sayısal veri bulunamadı.');
                return;
            }

            document.getElementById('cap-raw-data').value = values.join(', ');
            modal.classList.add('hidden');
            
            // Temizleme
            applyBtn.removeEventListener('click', applyHandler);
            
            this.analyze();
            Toast.success(`${values.length} adet veri başarıyla Excel'den aktarıldı ve analiz edildi!`);
        };

        applyBtn.addEventListener('click', applyHandler);

        // Cancel
        const cancelBtn = document.getElementById('btn-cancel-mapping');
        const closeBtn = document.getElementById('btn-close-map-modal');
        const hideModal = () => {
            modal.classList.add('hidden');
            applyBtn.removeEventListener('click', applyHandler);
        };
        if (cancelBtn) cancelBtn.addEventListener('click', hideModal);
        if (closeBtn) closeBtn.addEventListener('click', hideModal);

        modal.classList.remove('hidden');
    }
};
