// IE-Excel Pro v3.5 — ANSI/ASQ Z1.4 (ISO 2859-1) Kabul Örneklemesi & OC Eğrisi Modülü
// Örneklem Harf Kodu, n, Ac/Re Belirleme, Poisson Olasılık Dağılımı ve Formüllü Excel İhracı

const AcceptanceSampling = {
    // 1. Girdi Parametreleri
    params: {
        lotSize: 5000,
        level: 'II',
        planType: 'normal',
        aql: 2.5
    },

    // 2. Hesaplama Sonuçları
    results: {
        codeLetter: 'L',
        sampleSize: 200,
        ac: 10,
        re: 11,
        paAql: 0.98,
        producerRisk: 0.02,
        ocCurveData: []
    },

    // 3. ANSI/ASQ Z1.4 Tablo I — Örneklem Harf Kodları
    codeLetterTable: [
        { min: 2, max: 8, S1: 'A', S2: 'A', S3: 'A', S4: 'A', I: 'A', II: 'A', III: 'B' },
        { min: 9, max: 15, S1: 'A', S2: 'A', S3: 'A', S4: 'A', I: 'A', II: 'B', III: 'C' },
        { min: 16, max: 25, S1: 'A', S2: 'A', S3: 'B', S4: 'B', I: 'B', II: 'C', III: 'D' },
        { min: 26, max: 50, S1: 'A', S2: 'B', S3: 'B', S4: 'C', I: 'C', II: 'D', III: 'E' },
        { min: 51, max: 90, S1: 'B', S2: 'B', S3: 'C', S4: 'C', I: 'C', II: 'E', III: 'F' },
        { min: 91, max: 150, S1: 'B', S2: 'C', S3: 'D', S4: 'D', I: 'D', II: 'F', III: 'G' },
        { min: 151, max: 280, S1: 'B', S2: 'C', S3: 'D', S4: 'E', I: 'E', II: 'G', III: 'H' },
        { min: 281, max: 500, S1: 'B', S2: 'C', S3: 'E', S4: 'F', I: 'F', II: 'H', III: 'J' },
        { min: 501, max: 1200, S1: 'C', S2: 'C', S3: 'E', S4: 'G', I: 'G', II: 'J', III: 'K' },
        { min: 1201, max: 3200, S1: 'C', S2: 'D', S3: 'F', S4: 'H', I: 'H', II: 'K', III: 'L' },
        { min: 3201, max: 10000, S1: 'C', S2: 'D', S3: 'F', S4: 'J', I: 'J', II: 'L', III: 'M' },
        { min: 10001, max: 35000, S1: 'C', S2: 'D', S3: 'G', S4: 'K', I: 'K', II: 'M', III: 'N' },
        { min: 35001, max: 150000, S1: 'D', S2: 'E', S3: 'G', S4: 'L', I: 'L', II: 'N', III: 'P' },
        { min: 150001, max: 500000, S1: 'D', S2: 'E', S3: 'H', S4: 'M', I: 'M', II: 'P', III: 'Q' },
        { min: 500001, max: Infinity, S1: 'D', S2: 'E', S3: 'H', S4: 'N', I: 'N', II: 'Q', III: 'R' }
    ],

    // Harf Koduna Göre Örnek Hacimleri (n)
    letterSizes: {
        A: 2, B: 3, C: 5, D: 8, E: 13, F: 20, G: 32,
        H: 50, J: 80, K: 125, L: 200, M: 315, N: 500,
        P: 800, Q: 1250, R: 2000
    },

    // Tablo II-A: Normal Tek Katlı Muayene (Ac / Re)
    // Format: { Letter: { AQL: [Ac, Re] } }
    normalPlans: {
        A: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [0, 1], 2.5: [0, 1], 4.0: [0, 1], 6.5: [0, 1], 10.0: [1, 2] },
        B: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [0, 1], 2.5: [0, 1], 4.0: [0, 1], 6.5: [0, 1], 10.0: [1, 2] },
        C: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [0, 1], 2.5: [0, 1], 4.0: [0, 1], 6.5: [1, 2], 10.0: [1, 2] },
        D: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [0, 1], 2.5: [0, 1], 4.0: [1, 2], 6.5: [1, 2], 10.0: [2, 3] },
        E: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [0, 1], 2.5: [1, 2], 4.0: [1, 2], 6.5: [2, 3], 10.0: [3, 4] },
        F: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [0, 1], 1.5: [1, 2], 2.5: [1, 2], 4.0: [2, 3], 6.5: [3, 4], 10.0: [5, 6] },
        G: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [0, 1], 1.0: [1, 2], 1.5: [1, 2], 2.5: [2, 3], 4.0: [3, 4], 6.5: [5, 6], 10.0: [7, 8] },
        H: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [0, 1], 0.65: [1, 2], 1.0: [1, 2], 1.5: [2, 3], 2.5: [3, 4], 4.0: [5, 6], 6.5: [7, 8], 10.0: [10, 11] },
        J: { 0.10: [0, 1], 0.25: [0, 1], 0.40: [1, 2], 0.65: [1, 2], 1.0: [2, 3], 1.5: [3, 4], 2.5: [5, 6], 4.0: [7, 8], 6.5: [10, 11], 10.0: [14, 15] },
        K: { 0.10: [0, 1], 0.25: [1, 2], 0.40: [1, 2], 0.65: [2, 3], 1.0: [3, 4], 1.5: [5, 6], 2.5: [7, 8], 4.0: [10, 11], 6.5: [14, 15], 10.0: [21, 22] },
        L: { 0.10: [1, 2], 0.25: [1, 2], 0.40: [2, 3], 0.65: [3, 4], 1.0: [5, 6], 1.5: [7, 8], 2.5: [10, 11], 4.0: [14, 15], 6.5: [21, 22], 10.0: [21, 22] },
        M: { 0.10: [1, 2], 0.25: [2, 3], 0.40: [3, 4], 0.65: [5, 6], 1.0: [7, 8], 1.5: [10, 11], 2.5: [14, 15], 4.0: [21, 22], 6.5: [21, 22], 10.0: [21, 22] },
        N: { 0.10: [2, 3], 0.25: [3, 4], 0.40: [5, 6], 0.65: [7, 8], 1.0: [10, 11], 1.5: [14, 15], 2.5: [21, 22], 4.0: [21, 22], 6.5: [21, 22], 10.0: [21, 22] },
        P: { 0.10: [3, 4], 0.25: [5, 6], 0.40: [7, 8], 0.65: [10, 11], 1.0: [14, 15], 1.5: [21, 22], 2.5: [21, 22], 4.0: [21, 22], 6.5: [21, 22], 10.0: [21, 22] },
        Q: { 0.10: [5, 6], 0.25: [7, 8], 0.40: [10, 11], 0.65: [14, 15], 1.0: [21, 22], 1.5: [21, 22], 2.5: [21, 22], 4.0: [21, 22], 6.5: [21, 22], 10.0: [21, 22] },
        R: { 0.10: [7, 8], 0.25: [10, 11], 0.40: [14, 15], 0.65: [21, 22], 1.0: [21, 22], 1.5: [21, 22], 2.5: [21, 22], 4.0: [21, 22], 6.5: [21, 22], 10.0: [21, 22] }
    },

    /**
     * Modülü Başlat
     */
    init() {
        const lotInput = document.getElementById('sampling-lot-size');
        if (lotInput) {
            lotInput.addEventListener('input', (e) => {
                this.params.lotSize = Math.max(2, parseInt(e.target.value, 10) || 2);
                this.calculate();
            });
        }

        const levelSelect = document.getElementById('sampling-level');
        if (levelSelect) {
            levelSelect.addEventListener('change', (e) => {
                this.params.level = e.target.value;
                this.calculate();
            });
        }

        const aqlSelect = document.getElementById('sampling-aql');
        if (aqlSelect) {
            aqlSelect.addEventListener('change', (e) => {
                this.params.aql = parseFloat(e.target.value) || 2.5;
                this.calculate();
            });
        }

        const planSelect = document.getElementById('sampling-plan-type');
        if (planSelect) {
            planSelect.addEventListener('change', (e) => {
                this.params.planType = e.target.value;
                this.calculate();
            });
        }

        const exportBtn = document.getElementById('btn-export-sampling-xlsx');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        this.calculate();
    },

    /**
     * Dil Değişiminde Tetiklenir
     */
    updateLanguage() {
        this.render();
    },

    /**
     * Poisson Kümülatif Olasılık Fonksiyonu
     * P(X <= k | lambda) = SUM_{i=0..k} (e^-lambda * lambda^i / i!)
     */
    poissonCdf(k, lambda) {
        if (lambda <= 0) return 1.0;
        let sum = 0;
        let term = Math.exp(-lambda);
        sum += term;
        for (let i = 1; i <= k; i++) {
            term *= lambda / i;
            sum += term;
        }
        return Math.min(1.0, sum);
    },

    /**
     * Hesaplama Motoru
     */
    calculate() {
        const N = this.params.lotSize;
        const levelKey = this.params.level.replace('-', '');

        // 1. Harf Kodunu Bul
        const row = this.codeLetterTable.find(r => N >= r.min && N <= r.max) || this.codeLetterTable[this.codeLetterTable.length - 1];
        let code = row[levelKey] || row['II'] || 'L';

        // 2. Örnek Hacmi (n)
        let n = this.letterSizes[code] || 200;

        // 3. Ac ve Re Sınırları
        const planForLetter = this.normalPlans[code] || this.normalPlans['L'];
        let [ac, re] = planForLetter[this.params.aql] || [10, 11];

        // Sıkılaştırılmış / İndirgenmiş Düzeltmesi
        if (this.params.planType === 'tightened' && ac > 1) {
            ac = Math.max(0, ac - 1);
            re = ac + 1;
        } else if (this.params.planType === 'reduced') {
            n = Math.max(2, Math.round(n * 0.4));
            ac = Math.max(0, Math.round(ac * 0.4));
            re = ac + 2;
        }

        this.results.codeLetter = code;
        this.results.sampleSize = n;
        this.results.ac = ac;
        this.results.re = re;

        // 4. AQL Olasılığı ve Üretici Riski (Alpha)
        const pAql = this.params.aql / 100;
        const lambdaAql = n * pAql;
        const paAql = this.poissonCdf(ac, lambdaAql);
        this.results.paAql = paAql;
        this.results.producerRisk = Math.max(0, 1.0 - paAql);

        // 5. OC Eğrisi Veri Noktaları (p: %0 -> %10)
        this.results.ocCurveData = [];
        const maxP = Math.max(0.08, pAql * 3.5);
        const steps = 40;
        for (let i = 0; i <= steps; i++) {
            const pVal = (maxP / steps) * i;
            const lambda = n * pVal;
            const pa = this.poissonCdf(ac, lambda);
            this.results.ocCurveData.push({ p: pVal, pa: pa });
        }

        this.render();
    },

    /**
     * UI Güncelle
     */
    render() {
        const codeEl = document.getElementById('sampling-kpi-code');
        const nEl = document.getElementById('sampling-kpi-n');
        const acreEl = document.getElementById('sampling-kpi-acre');
        const alphaEl = document.getElementById('sampling-kpi-alpha');

        if (codeEl) codeEl.textContent = this.results.codeLetter;
        if (nEl) nEl.textContent = this.results.sampleSize.toLocaleString('tr-TR');
        if (acreEl) acreEl.textContent = `${this.results.ac} / ${this.results.re}`;
        if (alphaEl) alphaEl.textContent = `%${(this.results.producerRisk * 100).toFixed(1)}`;

        this.drawOcCurve();
    },

    /**
     * Canvas OC Eğrisi Çizimi
     */
    drawOcCurve() {
        const canvas = document.getElementById('canvas-sampling-oc');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const w = canvas.width;
        const h = canvas.height;

        const padLeft = 45;
        const padRight = 20;
        const padTop = 20;
        const padBottom = 35;

        const plotW = w - padLeft - padRight;
        const plotH = h - padTop - padBottom;

        const data = this.results.ocCurveData;
        if (!data || data.length === 0) return;

        const maxP = data[data.length - 1].p;

        // Izgara Çizgileri
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.08)';
        ctx.lineWidth = 1;

        // Yatay Izgaralar (Pa: 0, 0.25, 0.50, 0.75, 1.0)
        ctx.fillStyle = 'var(--text-secondary, #94a3b8)';
        ctx.font = '8px Inter, sans-serif';
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';

        for (let i = 0; i <= 4; i++) {
            const yVal = i * 0.25;
            const y = padTop + plotH - (yVal * plotH);

            ctx.beginPath();
            ctx.moveTo(padLeft, y);
            ctx.lineTo(w - padRight, y);
            ctx.stroke();

            ctx.fillText(`${(yVal * 100).toFixed(0)}%`, padLeft - 6, y);
        }

        // Düşey Izgaralar
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        for (let i = 0; i <= 4; i++) {
            const pVal = (maxP / 4) * i;
            const x = padLeft + (i / 4) * plotW;

            ctx.beginPath();
            ctx.moveTo(x, padTop);
            ctx.lineTo(x, padTop + plotH);
            ctx.stroke();

            ctx.fillText(`%${(pVal * 100).toFixed(1)}`, x, padTop + plotH + 5);
        }

        // X ve Y Eksen Etiketleri
        ctx.fillStyle = '#cbd5e1';
        ctx.font = 'bold 8.5px Inter, sans-serif';
        ctx.fillText('Gerçek Kusur Oranı (p %)', padLeft + plotW / 2, h - 12);

        ctx.save();
        ctx.translate(12, padTop + plotH / 2);
        ctx.rotate(-Math.PI / 2);
        ctx.textAlign = 'center';
        ctx.fillText('Kabul Olasılığı (Pa)', 0, 0);
        ctx.restore();

        // OC Eğrisini Çiz
        ctx.strokeStyle = '#38bdf8';
        ctx.lineWidth = 2.5;
        ctx.beginPath();

        data.forEach((pt, idx) => {
            const x = padLeft + (pt.p / maxP) * plotW;
            const y = padTop + plotH - (pt.pa * plotH);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();

        // AQL Düşey Kesikli Çizgisi
        const pAql = this.params.aql / 100;
        if (pAql <= maxP) {
            const aqlX = padLeft + (pAql / maxP) * plotW;
            const aqlY = padTop + plotH - (this.results.paAql * plotH);

            ctx.setLineDash([4, 4]);
            ctx.strokeStyle = '#fb923c';
            ctx.lineWidth = 1.5;

            // Düşey çizgi
            ctx.beginPath();
            ctx.moveTo(aqlX, padTop + plotH);
            ctx.lineTo(aqlX, aqlY);
            ctx.stroke();

            // Yatay çizgi (Pa seviyesi)
            ctx.beginPath();
            ctx.moveTo(padLeft, aqlY);
            ctx.lineTo(aqlX, aqlY);
            ctx.stroke();
            ctx.setLineDash([]);

            // AQL Noktası
            ctx.fillStyle = '#fb923c';
            ctx.beginPath();
            ctx.arc(aqlX, aqlY, 4, 0, 2 * Math.PI);
            ctx.fill();

            // Nokta Etiketi
            ctx.fillStyle = '#ffffff';
            ctx.font = 'bold 8px Inter, sans-serif';
            ctx.textAlign = 'left';
            ctx.fillText(`AQL (%${this.params.aql})`, aqlX + 6, aqlY - 6);
        }
    },

    /**
     * ANSI/ASQ Z1.4 Standart Kalite Kontrol Excel Raporu İhraç Et
     */
    async exportToExcel() {
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', AppState.currentLang));
            return;
        }

        try {
            const lang = AppState.currentLang;
            const defaultName = 'Kabul_Orneklemesi_Z1.4_Raporu.xlsx';
            
            const filePath = window.electronAPI.saveFile 
                ? await window.electronAPI.saveFile(defaultName)
                : null;

            if (!filePath) return;

            const response = await window.electronAPI.exportSpecializedReport(
                'acceptance-sampling',
                filePath,
                { params: this.params, results: this.results },
                lang
            );

            if (response && response.success) {
                const fileName = filePath.replace(/^.*[\\\/]/, '');
                Toast.success(I18n.getText('toastDownloaded', lang) + `\n👉 ${fileName}`);
            } else {
                Toast.error((response && response.error) || 'Excel export error');
            }
        } catch (error) {
            Toast.error(AppState.currentLang === 'TR' ? 'Excel oluşturma hatası: ' + error.message : 'Excel generation error: ' + error.message);
        }
    }
};

// Global export
window.AcceptanceSampling = AcceptanceSampling;
if (typeof module !== 'undefined') {
    module.exports = AcceptanceSampling;
}
