// IE-Excel Pro v3.2 — Yalın Üretim Değer Akışı Haritalama (VSM) Modülü
// Takt Süresi, Proses Lider Süresi (PLT), Süreç Döngü Verimliliği (PCE) ve Time Ladder Canvas Çizimi

const VsmAnalyst = {
    // Takt süresi ayarları
    workTime: 480, // Net çalışma süresi (dakika/gün)
    demand: 400,   // Müşteri talebi (adet/gün)

    // Süreç akış adımları
    // Varsayılan verilerle başlatıyoruz ki kullanıcı boş bir ekranla karşılaşmasın
    steps: [
        { id: 'step_1', type: 'process', name: 'Talaşlı İmalat', value: 45 },
        { id: 'step_2', type: 'inventory', name: 'Mesa Önü Stok', value: 120 },
        { id: 'step_3', type: 'process', name: 'Montaj Hattı', value: 60 },
        { id: 'step_4', type: 'inventory', name: 'Fırın Önü Stok', value: 80 },
        { id: 'step_5', type: 'process', name: 'Paketleme & Sevkiyat', value: 30 }
    ],

    // Hesaplama Sonuçları
    taktTime: 0,
    totalVA: 0,
    totalNVA: 0,
    totalPLT: 0,
    pce: 0,

    /**
     * Modülü başlat
     */
    init() {
        // Event Listeners bağlama
        const addStepBtn = document.getElementById('btn-add-vsm-step');
        if (addStepBtn) {
            addStepBtn.addEventListener('click', () => this.addStep());
        }

        const nameInput = document.getElementById('vsm-step-name');
        if (nameInput) {
            nameInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addStep();
            });
        }

        const valInput = document.getElementById('vsm-step-value');
        if (valInput) {
            valInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addStep();
            });
        }

        // Takt süresi girdilerinin değişimi
        const workTimeInput = document.getElementById('vsm-worktime-input');
        if (workTimeInput) {
            workTimeInput.addEventListener('input', (e) => {
                let v = parseFloat(e.target.value);
                if (isNaN(v) || v <= 0) v = 480;
                this.workTime = v;
                this.calculate();
            });
        }

        const demandInput = document.getElementById('vsm-demand-input');
        if (demandInput) {
            demandInput.addEventListener('input', (e) => {
                let v = parseFloat(e.target.value);
                if (isNaN(v) || v <= 0) v = 400;
                this.demand = v;
                this.calculate();
            });
        }

        // Excel Export Butonu
        const exportBtn = document.getElementById('btn-export-vsm-xlsx');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        // İlk render ve hesaplama
        this.render();
    },

    /**
     * Dil Güncelleme Tetikleyicisi
     */
    updateLanguage() {
        this.render();
    },

    /**
     * Yeni Akış Adımı Ekle
     */
    addStep() {
        const typeSelect = document.getElementById('vsm-step-type');
        const nameInput = document.getElementById('vsm-step-name');
        const valInput = document.getElementById('vsm-step-value');

        if (!typeSelect || !nameInput || !valInput) return;

        const type = typeSelect.value;
        const name = nameInput.value.trim();
        const value = parseFloat(valInput.value);

        const lang = AppState.currentLang;

        if (!name) {
            Toast.error(lang === 'TR' ? 'Lütfen geçerli bir adım adı girin.' : 'Please enter a valid step name.');
            return;
        }

        if (isNaN(value) || value <= 0) {
            Toast.error(lang === 'TR' ? 'Lütfen sıfırdan büyük bir sayısal değer girin.' : 'Please enter a positive numeric value.');
            return;
        }

        const id = 'step_' + Date.now();
        this.steps.push({ id, type, name, value });

        // Temizleme
        nameInput.value = '';
        valInput.value = '';
        nameInput.focus();

        Toast.success(lang === 'TR' ? 'Süreç adımı eklendi.' : 'Process step added.');
        this.render();
    },

    /**
     * Akış Adımı Sil
     */
    deleteStep(id) {
        const lang = AppState.currentLang;
        if (this.steps.length <= 1) {
            Toast.error(lang === 'TR' ? 'En az bir akış adımı kalmalıdır.' : 'At least one flow step must remain.');
            return;
        }

        this.steps = this.steps.filter(s => s.id !== id);
        this.render();
    },

    /**
     * Adımları Çiz ve Hesapla
     */
    render() {
        const tbody = document.getElementById('vsm-steps-tbody');
        if (!tbody) return;

        const lang = AppState.currentLang;

        tbody.innerHTML = this.steps.map((step, idx) => {
            const isProcess = step.type === 'process';
            
            // Hesaplanan Süre Değerleri Gösterimi
            let calculatedDesc = '';
            if (isProcess) {
                calculatedDesc = `${step.value.toFixed(1)} ${I18n.getText('vsmUnitSeconds', lang)}`;
            } else {
                // Envanter -> Müşteri talebine bölünür (gün cinsinden bekleme süresi)
                const days = step.value / this.demand;
                calculatedDesc = `${days.toFixed(2)} ${I18n.getText('vsmUnitDays', lang)}`;
            }

            return `
                <tr>
                    <td style="text-align: center; font-weight: 500;">${idx + 1}</td>
                    <td>
                        <span class="badge" style="background: ${isProcess ? 'rgba(34,211,238,0.15)' : 'rgba(249,115,22,0.15)'}; color: ${isProcess ? 'var(--accent-cyan)' : '#f97316'}; border: none;">
                            ${isProcess ? I18n.getText('typeProcess', lang).split(' ')[0] : I18n.getText('typeInventory', lang).split(' ')[0]}
                        </span>
                    </td>
                    <td style="font-weight: 600;">${step.name}</td>
                    <td style="text-align: right; font-family: var(--font-mono);">${step.value.toFixed(1)} ${isProcess ? I18n.getText('vsmUnitSeconds', lang) : I18n.getText('vsmUnitPieces', lang)}</td>
                    <td style="text-align: right; font-weight: 600; font-family: var(--font-mono);">${calculatedDesc}</td>
                    <td style="text-align: center;">
                        <button class="btn btn-close-modal" style="position:static; padding: 2px 6px; background:transparent; border:none; color:var(--text-secondary);" onclick="VsmAnalyst.deleteStep('${step.id}')">&times;</button>
                    </td>
                </tr>
            `;
        }).join('');

        this.calculate();
    },

    /**
     * VSM Hesaplama Motoru
     */
    calculate() {
        const lang = AppState.currentLang;

        // 1. Takt Süresi Hesabı (Çalışma süresi saniyeye çevrilir)
        // TT = (Net Çalışma Süresi (Dakika) * 60) / Müşteri Talebi
        this.taktTime = (this.workTime * 60) / this.demand;

        // 2. VA ve NVA Sürelerini Topla
        this.totalVA = 0;
        this.totalNVA = 0;

        // 1 gün = net çalışma süresi kadar saniye (akışın saniye bazında toplanabilmesi için)
        const netDaySeconds = this.workTime * 60;

        this.steps.forEach(step => {
            if (step.type === 'process') {
                this.totalVA += step.value; // Çevrim süresi doğrudan saniye
            } else {
                // Envanter bekleme süresi (Gün) = Envanter Hacmi / Günlük Talep
                const waitDays = step.value / this.demand;
                // Saniyeye çevir (Net çalışma süresine göre)
                const waitSeconds = waitDays * netDaySeconds;
                this.totalNVA += waitSeconds;
            }
        });

        this.totalPLT = this.totalVA + this.totalNVA;

        // Süreç Döngü Verimliliği (PCE) = VA / PLT
        this.pce = this.totalPLT > 0 ? (this.totalVA / this.totalPLT) * 100 : 0;

        // 3. KPI Panellerini Güncelle
        const kpiTakt = document.getElementById('vsm-kpi-takt');
        const kpiPce = document.getElementById('vsm-kpi-pce');
        const kpiVa = document.getElementById('vsm-kpi-va');
        const kpiPlt = document.getElementById('vsm-kpi-plt');

        if (kpiTakt) kpiTakt.textContent = `${this.taktTime.toFixed(2)} sn`;
        if (kpiPce) kpiPce.textContent = `${this.pce.toFixed(2)}%`;
        if (kpiVa) kpiVa.textContent = `${this.totalVA.toFixed(1)} sn`;
        
        if (kpiPlt) {
            const pltDays = this.totalPLT / netDaySeconds;
            kpiPlt.textContent = `${pltDays.toFixed(2)} gün (${this.totalPLT.toFixed(0)} sn)`;
        }

        // 4. Canvas Grafik Çizimi
        this.drawTimeLadder();
    },

    /**
     * VSM Saw-tooth Zaman Merdiveni Çizimi (Native Canvas)
     */
    drawTimeLadder() {
        const canvas = document.getElementById('canvas-vsm-ladder');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const n = this.steps.length;
        if (n === 0) return;

        const padding = { top: 40, right: 30, bottom: 40, left: 30 };
        const w = canvas.width - padding.left - padding.right;
        const stepWidth = w / n;

        // Zaman Merdiveni Düzey Y koordinatları
        const yProcess = 70;   // Üst kademe (Proses - VA)
        const yInventory = 130; // Alt kademe (Envanter - NVA)

        ctx.lineWidth = 2;
        ctx.strokeStyle = '#cbd5e1';

        // Başlangıç noktası
        let currentX = padding.left;
        let lastY = yProcess; // Merdivene üstten başlıyoruz

        ctx.beginPath();
        ctx.moveTo(currentX, lastY);

        this.steps.forEach((step, idx) => {
            const isProcess = step.type === 'process';
            const targetY = isProcess ? yProcess : yInventory;

            // Düşey çizgi (Eğer seviye değişiyorsa)
            if (targetY !== lastY) {
                ctx.lineTo(currentX, targetY);
            }

            // Yatay çizgi (Kademe süresi boyu)
            currentX += stepWidth;
            ctx.lineTo(currentX, targetY);

            lastY = targetY;
        });
        ctx.stroke();

        // 2. Metinler ve İkonlar Çizimi
        currentX = padding.left;
        const lang = AppState.currentLang;

        this.steps.forEach((step, idx) => {
            const isProcess = step.type === 'process';
            const midX = currentX + stepWidth / 2;

            // Dikey sınır çizgileri (Kesikli kılavuzlar)
            ctx.save();
            ctx.strokeStyle = 'rgba(255, 255, 255, 0.05)';
            ctx.setLineDash([3, 3]);
            ctx.beginPath();
            ctx.moveTo(currentX, 20);
            ctx.lineTo(currentX, canvas.height - 20);
            ctx.stroke();
            ctx.restore();

            if (isProcess) {
                // Üst Kutu (Proses Kutusu)
                ctx.fillStyle = 'rgba(34, 211, 238, 0.08)';
                ctx.strokeStyle = step.value > this.taktTime ? '#ef4444' : 'var(--accent-cyan)'; // Darboğaz kontrolü
                ctx.lineWidth = 1.5;
                ctx.fillRect(currentX + 5, yProcess - 45, stepWidth - 10, 35);
                ctx.strokeRect(currentX + 5, yProcess - 45, stepWidth - 10, 35);

                // Proses İsmi ve C/T
                ctx.fillStyle = '#ffffff';
                ctx.font = 'bold 8px Inter, sans-serif';
                ctx.textAlign = 'center';
                ctx.textBaseline = 'middle';
                
                // Uzun isimleri kısalt
                let displayName = step.name;
                if (displayName.length > 10) displayName = displayName.substring(0, 9) + '..';

                ctx.fillText(displayName, midX, yProcess - 34);
                
                ctx.fillStyle = step.value > this.taktTime ? '#ef4444' : 'var(--accent-cyan)';
                ctx.font = '9px var(--font-mono)';
                ctx.fillText(`C/T:${step.value.toFixed(0)}s`, midX, yProcess - 18);

                // Zaman merdiveni üst basamak değeri (VA saniye)
                ctx.fillStyle = '#a855f7'; // mor
                ctx.font = 'bold 9px var(--font-mono)';
                ctx.fillText(`${step.value.toFixed(0)}s`, midX, yProcess - 5);

            } else {
                // Envanter Üçgen Simgesi (Sarı Üçgen içinde "I")
                const triX = midX;
                const triY = yInventory - 10;
                
                ctx.beginPath();
                ctx.moveTo(triX, triY - 12);
                ctx.lineTo(triX - 12, triY + 8);
                ctx.lineTo(triX + 12, triY + 8);
                ctx.closePath();
                ctx.fillStyle = 'rgba(249, 115, 22, 0.15)';
                ctx.fill();
                ctx.strokeStyle = '#f97316';
                ctx.lineWidth = 1.5;
                ctx.stroke();

                ctx.fillStyle = '#f97316';
                ctx.font = 'bold 10px Inter, sans-serif';
                ctx.textAlign = 'center';
                ctx.textBaseline = 'middle';
                ctx.fillText('I', triX, triY + 1);

                // Alt basamak değeri (NVA bekleme günü)
                const waitDays = step.value / this.demand;
                ctx.fillStyle = '#cbd5e1';
                ctx.font = '9px var(--font-mono)';
                ctx.fillText(`${step.value} ad`, midX, yInventory + 18);

                ctx.fillStyle = '#f97316';
                ctx.font = 'bold 9px var(--font-mono)';
                ctx.fillText(`${waitDays.toFixed(2)}g`, midX, yInventory + 5);
            }

            currentX += stepWidth;
        });

        // Son sağ sınır çizgisi
        ctx.save();
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.05)';
        ctx.setLineDash([3, 3]);
        ctx.beginPath();
        ctx.moveTo(currentX, 20);
        ctx.lineTo(currentX, canvas.height - 20);
        ctx.stroke();
        ctx.restore();

        // 3. Takt Süresi Sınırını Proses Seviyesinde Kırmızı Kesikli Çizgiyle Göster
        ctx.save();
        ctx.strokeStyle = 'rgba(239, 68, 68, 0.4)';
        ctx.lineWidth = 1;
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        ctx.moveTo(padding.left, yProcess - 50);
        ctx.lineTo(canvas.width - padding.right, yProcess - 50);
        ctx.stroke();
        ctx.restore();
    },

    /**
     * VSM Raporunu Formüllerle Excel Olarak İhraç Et
     */
    async exportToExcel() {
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', AppState.currentLang));
            return;
        }

        try {
            const lang = AppState.currentLang;
            const defaultName = 'Lean_VSM_Deger_Akisi_Raporu.xlsx';

            const filePath = window.electronAPI.saveFile 
                ? await window.electronAPI.saveFile(defaultName)
                : null;

            if (!filePath) return;

            const response = await window.electronAPI.exportSpecializedReport(
                'vsm-analyst',
                filePath,
                { workTime: this.workTime, demand: this.demand, steps: this.steps },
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

// Global export for HTML event listeners
window.VsmAnalyst = VsmAnalyst;
if (typeof module !== 'undefined') {
    module.exports = VsmAnalyst;
}
