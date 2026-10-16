// IE-Excel Pro v3.4 — Karbon Ayak İzi & Sürdürülebilirlik Analizörü Modülü
// GHG Protokolü (Scope 1, 2, 3), Ürün Emisyon Yoğunluğu, Ağaç Dengeleme ve Excel İhracı

const CarbonFootprint = {
    // Standart GHG Emisyon Faktörleri (kg CO2e / birim)
    factors: {
        naturalGas: 2.02,    // kg CO2e / m3
        diesel: 2.68,        // kg CO2e / Litre
        lpg: 1.51,           // kg CO2e / Litre
        electricity: 0.44,   // kg CO2e / kWh (Türkiye ulusal şebeke ortalaması)
        logistics: 0.12,     // kg CO2e / ton.km (Karayolu kamyon nakliyesi)
        commute: 0.15,       // kg CO2e / km (Personel servis/binek araç)
        waste: 0.58,         // kg CO2e / kg (Düzenli depolama katı atık)
        treeOffsetYear: 22   // 1 yetişkin ağacın yılda absorbe ettiği CO2 (kg)
    },

    // Girdi Parametreleri
    inputs: {
        naturalGas: 45000,
        diesel: 12500,
        lpg: 3000,
        electricity: 180000,
        logistics: 65000,
        commute: 35000,
        waste: 8500,
        production: 250000
    },

    // Hesaplama Sonuçları
    results: {
        scope1: 0,
        scope2: 0,
        scope3: 0,
        total: 0,
        perUnit: 0,
        treesNeeded: 0
    },

    /**
     * Modülü Başlat
     */
    init() {
        const inputMap = [
            { id: 'carbon-natural-gas', key: 'naturalGas' },
            { id: 'carbon-diesel', key: 'diesel' },
            { id: 'carbon-lpg', key: 'lpg' },
            { id: 'carbon-electricity', key: 'electricity' },
            { id: 'carbon-logistics', key: 'logistics' },
            { id: 'carbon-commute', key: 'commute' },
            { id: 'carbon-waste', key: 'waste' },
            { id: 'carbon-production', key: 'production' }
        ];

        inputMap.forEach(({ id, key }) => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('input', (e) => {
                    const val = parseFloat(e.target.value) || 0;
                    this.inputs[key] = Math.max(0, val);
                    this.calculate();
                });
            }
        });

        // Excel Export Butonu
        const exportBtn = document.getElementById('btn-export-carbon-xlsx');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        // İlk hesaplama ve çizim
        this.calculate();
    },

    /**
     * Dil Değişiminde Tetiklenir
     */
    updateLanguage() {
        this.render();
    },

    /**
     * Karbon Emisyonlarını Hesapla
     */
    calculate() {
        // Scope 1: Doğrudan Tüketimler (ton CO2e)
        const s1_ng = this.inputs.naturalGas * this.factors.naturalGas;
        const s1_diesel = this.inputs.diesel * this.factors.diesel;
        const s1_lpg = this.inputs.lpg * this.factors.lpg;
        this.results.scope1 = (s1_ng + s1_diesel + s1_lpg) / 1000;

        // Scope 2: Şebeke Elektriği (ton CO2e)
        const s2_elec = this.inputs.electricity * this.factors.electricity;
        this.results.scope2 = s2_elec / 1000;

        // Scope 3: Dolaylı Lojistik ve Atık (ton CO2e)
        const s3_log = this.inputs.logistics * this.factors.logistics;
        const s3_comm = this.inputs.commute * this.factors.commute;
        const s3_waste = this.inputs.waste * this.factors.waste;
        this.results.scope3 = (s3_log + s3_comm + s3_waste) / 1000;

        // Toplam Emisyon (ton CO2e)
        this.results.total = this.results.scope1 + this.results.scope2 + this.results.scope3;

        // Birim Ürün Başına Düşen Karbon Ayak İzi (kg CO2e / adet)
        const prod = this.inputs.production > 0 ? this.inputs.production : 1;
        this.results.perUnit = (this.results.total * 1000) / prod;

        // Ağaç Dengeleme (Yetişkin ağaç sayısı / yıl)
        this.results.treesNeeded = Math.round((this.results.total * 1000) / this.factors.treeOffsetYear);

        this.render();
    },

    /**
     * Arayüz ve KPI Kartlarını Güncelle
     */
    render() {
        const totalEl = document.getElementById('carbon-kpi-total');
        const perUnitEl = document.getElementById('carbon-kpi-per-unit');
        const treesEl = document.getElementById('carbon-kpi-trees');

        if (totalEl) totalEl.textContent = `${this.results.total.toLocaleString('tr-TR', { maximumFractionDigits: 1 })} ton`;
        if (perUnitEl) perUnitEl.textContent = `${this.results.perUnit.toFixed(3)} kg`;
        if (treesEl) treesEl.textContent = `${this.results.treesNeeded.toLocaleString('tr-TR')} ağaç`;

        this.drawDonutChart();
    },

    /**
     * Canvas Donut (Halka) Grafik Çizimi
     */
    drawDonutChart() {
        const canvas = document.getElementById('canvas-carbon-donut');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const w = canvas.width;
        const h = canvas.height;
        const centerX = w * 0.38;
        const centerY = h / 2;
        const radius = Math.min(centerX, centerY) - 15;
        const innerRadius = radius * 0.58;

        const total = this.results.total;
        const s1 = this.results.scope1;
        const s2 = this.results.scope2;
        const s3 = this.results.scope3;

        const lang = AppState.currentLang;

        const slices = [
            { label: 'Scope 1 (Doğrudan)', labelEN: 'Scope 1 (Direct)', value: s1, color: '#fb923c' },
            { label: 'Scope 2 (Elektrik)', labelEN: 'Scope 2 (Electricity)', value: s2, color: '#38bdf8' },
            { label: 'Scope 3 (Değer Zinciri)', labelEN: 'Scope 3 (Supply Chain)', value: s3, color: '#a78bfa' }
        ];

        let startAngle = -Math.PI / 2;

        if (total > 0) {
            slices.forEach(slice => {
                const sliceAngle = (slice.value / total) * (2 * Math.PI);
                const endAngle = startAngle + sliceAngle;

                ctx.beginPath();
                ctx.arc(centerX, centerY, radius, startAngle, endAngle);
                ctx.arc(centerX, centerY, innerRadius, endAngle, startAngle, true);
                ctx.closePath();
                ctx.fillStyle = slice.color;
                ctx.fill();

                startAngle = endAngle;
            });
        } else {
            // Boş çember
            ctx.beginPath();
            ctx.arc(centerX, centerY, radius, 0, 2 * Math.PI);
            ctx.arc(centerX, centerY, innerRadius, 2 * Math.PI, 0, true);
            ctx.closePath();
            ctx.fillStyle = 'rgba(255, 255, 255, 0.1)';
            ctx.fill();
        }

        // Merkez Yazısı (Toplam Ton)
        ctx.fillStyle = '#ffffff';
        ctx.font = 'bold 15px Inter, sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(`${Math.round(total)}`, centerX, centerY - 6);
        ctx.font = '9px Inter, sans-serif';
        ctx.fillStyle = 'var(--text-secondary, #94a3b8)';
        ctx.fillText('ton CO₂e', centerX, centerY + 12);

        // Sağ Taraf: Lejant ve Yüzdeler
        const legendX = w * 0.65;
        let legendY = 45;

        slices.forEach(slice => {
            const pct = total > 0 ? ((slice.value / total) * 100).toFixed(1) : '0.0';
            const labelText = lang === 'TR' ? slice.label : slice.labelEN;

            // Renk Kutusu
            ctx.fillStyle = slice.color;
            ctx.fillRect(legendX, legendY - 8, 10, 10);

            // Başlık
            ctx.fillStyle = '#e2e8f0';
            ctx.font = 'bold 10px Inter, sans-serif';
            ctx.textAlign = 'left';
            ctx.textBaseline = 'middle';
            ctx.fillText(labelText, legendX + 16, legendY - 3);

            // Değer & Yüzde
            ctx.fillStyle = slice.color;
            ctx.font = '9px Inter, sans-serif';
            ctx.fillText(`${slice.value.toFixed(1)} ton (%${pct})`, legendX + 16, legendY + 11);

            legendY += 45;
        });
    },

    /**
     * GHG Protokolü Uyumlu Formüllü Excel Raporu İhraç Et
     */
    async exportToExcel() {
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', AppState.currentLang));
            return;
        }

        try {
            const lang = AppState.currentLang;
            const defaultName = 'Karbon_Ayak_Izi_GHG_Raporu.xlsx';

            const filePath = window.electronAPI.saveFile 
                ? await window.electronAPI.saveFile(defaultName)
                : null;

            if (!filePath) return;

            const response = await window.electronAPI.exportSpecializedReport(
                'carbon-footprint',
                filePath,
                { inputs: this.inputs, factors: this.factors },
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
window.CarbonFootprint = CarbonFootprint;
if (typeof module !== 'undefined') {
    module.exports = CarbonFootprint;
}
