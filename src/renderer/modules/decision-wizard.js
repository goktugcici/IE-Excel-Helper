// IE-Excel Pro v3.1 — AHP & TOPSIS Çok Kriterli Karar Verme Sihirbazı
// Gelişmiş karar matrisi analizleri, tutarlılık oranı (CR) hesabı, TOPSIS sıralama motoru

const DecisionWizard = {
    // Kriterler: { id, name, direction: 'benefit' | 'cost' }
    criteria: [
        { id: 'c1', name: 'Fiyat (Price)', direction: 'cost' },
        { id: 'c2', name: 'Kalite (Quality)', direction: 'benefit' },
        { id: 'c3', name: 'Lojistik (Logistics)', direction: 'benefit' }
    ],

    // Alternatifler: { id, name }
    alternatives: [
        { id: 'a1', name: 'Tedarikçi A' },
        { id: 'a2', name: 'Tedarikçi B' },
        { id: 'a3', name: 'Tedarikçi C' }
    ],

    // AHP karşılaştırma değerleri: { 'c1-c2': 0, 'c1-c3': 0, 'c2-c3': 0 }
    // Slider değerleri: -8 (Sol kriter mutlak üstün), 0 (Eşit), 8 (Sağ kriter mutlak üstün)
    comparisons: {},

    // TOPSIS puan matrisi: { altId: { critId: score } }
    topsisMatrix: {},

    // Hesaplama Sonuçları
    weights: {},     // Kriter ağırlıkları { c1: weight }
    closeness: [],   // TOPSIS sonuçları: [ { id, name, score } ]
    consistencyRatio: 0.0,
    isConsistent: true,

    // AHP Saaty Rastgele Tutarlılık Göstergeleri (Random Index - RI)
    saatyRI: {
        1: 0.00, 2: 0.00, 3: 0.58, 4: 0.90, 5: 1.12,
        6: 1.24, 7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49
    },

    /**
     * Modülü Başlat
     */
    init() {
        // Girdi Butonlarını Bağla
        const addCritBtn = document.getElementById('btn-add-criterion');
        if (addCritBtn) {
            addCritBtn.addEventListener('click', () => this.addCriterion());
        }

        const addCritInput = document.getElementById('decision-criterion-input');
        if (addCritInput) {
            addCritInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addCriterion();
            });
        }

        const addAltBtn = document.getElementById('btn-add-alternative');
        if (addAltBtn) {
            addAltBtn.addEventListener('click', () => this.addAlternative());
        }

        const addAltInput = document.getElementById('decision-alternative-input');
        if (addAltInput) {
            addAltInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addAlternative();
            });
        }

        // Excel Export Butonu
        const exportBtn = document.getElementById('btn-export-decision-xlsx');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        // Varsayılan TOPSIS puanlarını doldur
        this._initTopsisScores();

        // UI Güncelle ve Hesapla
        this.render();
    },

    /**
     * Dili güncelle
     */
    updateLanguage() {
        this.render();
    },

    /**
     * Varsayılan TOPSIS puanlarını ata
     */
    _initTopsisScores() {
        const defaultScores = {
            'a1': { 'c1': 80, 'c2': 90, 'c3': 70 },
            'a2': { 'c1': 95, 'c2': 75, 'c3': 85 },
            'a3': { 'c1': 70, 'c2': 85, 'c3': 90 }
        };

        this.criteria.forEach(c => {
            this.alternatives.forEach(a => {
                if (!this.topsisMatrix[a.id]) {
                    this.topsisMatrix[a.id] = {};
                }
                if (this.topsisMatrix[a.id][c.id] === undefined) {
                    this.topsisMatrix[a.id][c.id] = defaultScores[a.id]?.[c.id] || 50;
                }
            });
        });
    },

    /**
     * Kriter Ekle
     */
    addCriterion() {
        const input = document.getElementById('decision-criterion-input');
        if (!input) return;

        const name = input.value.trim();
        if (!name) {
            Toast.error(AppState.currentLang === 'TR' ? 'Lütfen geçerli bir kriter adı girin.' : 'Please enter a valid criterion name.');
            return;
        }

        const id = 'c_' + Date.now();
        this.criteria.push({ id, name, direction: 'benefit' });
        input.value = '';

        // Yeni kriter için TOPSIS matrisini güncelle
        this.alternatives.forEach(a => {
            if (!this.topsisMatrix[a.id]) this.topsisMatrix[a.id] = {};
            this.topsisMatrix[a.id][id] = 50; // Varsayılan puan
        });

        Toast.success(AppState.currentLang === 'TR' ? 'Kriter eklendi.' : 'Criterion added.');
        this.render();
    },

    /**
     * Kriter Sil
     */
    deleteCriterion(id) {
        if (this.criteria.length <= 2) {
            Toast.error(AppState.currentLang === 'TR' ? 'En az 2 kriter bulunmalıdır.' : 'At least 2 criteria are required.');
            return;
        }

        this.criteria = this.criteria.filter(c => c.id !== id);
        
        // TOPSIS matrisinden sütunu sil
        this.alternatives.forEach(a => {
            if (this.topsisMatrix[a.id]) {
                delete this.topsisMatrix[a.id][id];
            }
        });

        // Karşılaştırma çiftlerini temizle
        Object.keys(this.comparisons).forEach(key => {
            if (key.includes(id)) delete this.comparisons[key];
        });

        this.render();
    },

    /**
     * Alternatif Ekle
     */
    addAlternative() {
        const input = document.getElementById('decision-alternative-input');
        if (!input) return;

        const name = input.value.trim();
        if (!name) {
            Toast.error(AppState.currentLang === 'TR' ? 'Lütfen geçerli bir alternatif adı girin.' : 'Please enter a valid alternative name.');
            return;
        }

        const id = 'a_' + Date.now();
        this.alternatives.push({ id, name });
        input.value = '';

        // Yeni alternatif için TOPSIS puanlarını başlat
        this.topsisMatrix[id] = {};
        this.criteria.forEach(c => {
            this.topsisMatrix[id][c.id] = 50;
        });

        Toast.success(AppState.currentLang === 'TR' ? 'Alternatif eklendi.' : 'Alternative added.');
        this.render();
    },

    /**
     * Alternatif Sil
     */
    deleteAlternative(id) {
        if (this.alternatives.length <= 2) {
            Toast.error(AppState.currentLang === 'TR' ? 'En az 2 alternatif bulunmalıdır.' : 'At least 2 alternatives are required.');
            return;
        }

        this.alternatives = this.alternatives.filter(a => a.id !== id);
        delete this.topsisMatrix[id];

        this.render();
    },

    /**
     * Kriter Yönünü Değiştir (Benefit / Cost)
     */
    toggleCriterionDirection(id) {
        const crit = this.criteria.find(c => c.id === id);
        if (crit) {
            crit.direction = crit.direction === 'benefit' ? 'cost' : 'benefit';
            this.renderCriteriaList();
            this.calculate();
        }
    },

    /**
     * Tüm Listeleri ve Hesaplamaları Render Et
     */
    render() {
        this.renderCriteriaList();
        this.renderAlternativesList();
        this.renderAhpSliders();
        this.renderTopsisTable();
        this.calculate();
    },

    /**
     * Kriter Listesini Çiz
     */
    renderCriteriaList() {
        const container = document.getElementById('criteria-list-container');
        if (!container) return;
        const lang = AppState.currentLang;

        container.innerHTML = this.criteria.map(c => `
            <div class="field-item" style="display: flex; align-items: center; justify-content: space-between; background: rgba(255,255,255,0.02); padding: 6px 10px; border-radius: 6px; border: 1px solid var(--border-color);">
                <span style="font-weight: 500; font-size: 0.85rem;">${c.name}</span>
                <div style="display: flex; align-items: center; gap: 8px;">
                    <button class="btn" style="padding: 2px 6px; font-size: 0.75rem; background: ${c.direction === 'benefit' ? 'rgba(16,185,129,0.15)' : 'rgba(239,68,68,0.15)'}; color: ${c.direction === 'benefit' ? '#10b981' : '#ef4444'}; border: none;" onclick="DecisionWizard.toggleCriterionDirection('${c.id}')">
                        ${c.direction === 'benefit' ? I18n.getText('directionBenefit', lang) : I18n.getText('directionCost', lang)}
                    </button>
                    <button class="btn btn-close-modal" style="position:static; padding: 2px 6px; background:transparent; border:none; color:var(--text-secondary);" onclick="DecisionWizard.deleteCriterion('${c.id}')">&times;</button>
                </div>
            </div>
        `).join('');
    },

    /**
     * Alternatif Listesini Çiz
     */
    renderAlternativesList() {
        const container = document.getElementById('alternatives-list-container');
        if (!container) return;

        container.innerHTML = this.alternatives.map(a => `
            <div class="field-item" style="display: flex; align-items: center; justify-content: space-between; background: rgba(255,255,255,0.02); padding: 6px 10px; border-radius: 6px; border: 1px solid var(--border-color);">
                <span style="font-weight: 500; font-size: 0.85rem;">${a.name}</span>
                <button class="btn btn-close-modal" style="position:static; padding: 2px 6px; background:transparent; border:none; color:var(--text-secondary);" onclick="DecisionWizard.deleteAlternative('${a.id}')">&times;</button>
            </div>
        `).join('');
    },

    /**
     * AHP İkili Kıyaslama Kaydırıcılarını Çiz
     */
    renderAhpSliders() {
        const container = document.getElementById('ahp-pairs-container');
        if (!container) return;

        const pairs = [];
        const n = this.criteria.length;

        for (let i = 0; i < n; i++) {
            for (let j = i + 1; j < n; j++) {
                pairs.push({ cA: this.criteria[i], cB: this.criteria[j] });
            }
        }

        if (pairs.length === 0) {
            container.innerHTML = `<div style="text-align:center; color:var(--text-secondary); font-size:0.85rem; padding: 20px 0;">Kıyaslama yapılacak yeterli kriter bulunamadı.</div>`;
            return;
        }

        container.innerHTML = pairs.map(pair => {
            const pairKey = `${pair.cA.id}-${pair.cB.id}`;
            if (this.comparisons[pairKey] === undefined) {
                this.comparisons[pairKey] = 0; // Başlangıçta eşit (1)
            }
            const val = this.comparisons[pairKey];

            // Saaty değer açıklaması
            let scaleDesc = '=';
            if (val < 0) {
                scaleDesc = `${pair.cA.name} (+${Math.abs(val) + 1})`;
            } else if (val > 0) {
                scaleDesc = `${pair.cB.name} (+${val + 1})`;
            }

            return `
                <div style="background: rgba(255,255,255,0.01); border: 1px solid var(--border-color); padding: 10px; border-radius: 8px;">
                    <div style="display: flex; justify-content: space-between; font-size: 0.8rem; margin-bottom: 4px; font-weight: 500;">
                        <span style="color: var(--accent-cyan);">${pair.cA.name}</span>
                        <span style="background: rgba(34,211,238,0.15); color: var(--accent-cyan); padding: 1px 6px; border-radius: 4px; font-size: 0.75rem;">${scaleDesc}</span>
                        <span style="color: #a855f7;">${pair.cB.name}</span>
                    </div>
                    <div style="display: flex; align-items: center; gap: 10px;">
                        <span style="font-size: 0.7rem; color: var(--text-secondary);">9</span>
                        <input type="range" min="-8" max="8" value="${val}" class="slider" style="flex:1;" oninput="DecisionWizard.updateComparison('${pairKey}', this.value)">
                        <span style="font-size: 0.7rem; color: var(--text-secondary);">9</span>
                    </div>
                </div>
            `;
        }).join('');
    },

    /**
     * Slider Değişikliğini Dinle
     */
    updateComparison(pairKey, val) {
        this.comparisons[pairKey] = parseInt(val, 10);
        this.calculate();
    },

    /**
     * TOPSIS Puanlama Tablosunu Çiz
     */
    renderTopsisTable() {
        const table = document.getElementById('topsis-matrix-table');
        if (!table) return;

        // Tabloyu sıfırla ve varsayılan puanları doldur
        this._initTopsisScores();

        // Başlık satırı
        let headerHtml = `
            <thead>
                <tr>
                    <th style="text-align: left;">Alternatif / Kriter</th>
        `;
        this.criteria.forEach(c => {
            headerHtml += `<th style="text-align: center;">${c.name}</th>`;
        });
        headerHtml += `</tr></thead>`;

        // Alternatif satırları
        let bodyHtml = '<tbody>';
        this.alternatives.forEach(alt => {
            bodyHtml += `
                <tr>
                    <td style="font-weight: 600; text-align: left;">${alt.name}</td>
            `;
            this.criteria.forEach(crit => {
                const score = this.topsisMatrix[alt.id][crit.id] || 50;
                bodyHtml += `
                    <td style="text-align: center;">
                        <input type="number" min="0" max="100" class="form-input mini" value="${score}" 
                               style="width: 60px; text-align: center; margin: 0 auto; display: block;"
                               onchange="DecisionWizard.updateTopsisScore('${alt.id}', '${crit.id}', this.value)">
                    </td>
                `;
            });
            bodyHtml += '</tr>';
        });
        bodyHtml += '</tbody>';

        table.innerHTML = headerHtml + bodyHtml;
    },

    /**
     * TOPSIS Puan Değişikliğini Dinle
     */
    updateTopsisScore(altId, critId, val) {
        let score = parseInt(val, 10);
        if (isNaN(score)) score = 50;
        score = Math.max(0, Math.min(100, score));

        if (!this.topsisMatrix[altId]) this.topsisMatrix[altId] = {};
        this.topsisMatrix[altId][critId] = score;

        this.calculate();
    },

    /**
     * AHP ve TOPSIS Matematiksel Hesaplamaları
     */
    calculate() {
        const n = this.criteria.length;
        if (n < 2) return;

        // --- 1. AHP HESAPLAMA MOTORU ---
        // Karşılaştırma matrisini kur (A[n][n])
        const A = Array(n).fill(0).map(() => Array(n).fill(1));

        for (let i = 0; i < n; i++) {
            for (let j = i + 1; j < n; j++) {
                const pairKey = `${this.criteria[i].id}-${this.criteria[j].id}`;
                const sliderVal = this.comparisons[pairKey] || 0;

                if (sliderVal === 0) {
                    A[i][j] = 1.0;
                    A[j][i] = 1.0;
                } else if (sliderVal < 0) {
                    // Kriter i üstün
                    const saatyVal = Math.abs(sliderVal) + 1.0;
                    A[i][j] = saatyVal;
                    A[j][i] = 1.0 / saatyVal;
                } else {
                    // Kriter j üstün
                    const saatyVal = sliderVal + 1.0;
                    A[i][j] = 1.0 / saatyVal;
                    A[j][i] = saatyVal;
                }
            }
        }

        // Sütun Toplamları
        const colSums = Array(n).fill(0);
        for (let j = 0; j < n; j++) {
            for (let i = 0; i < n; i++) {
                colSums[j] += A[i][j];
            }
        }

        // Matris Normalizasyonu ve Kriter Ağırlıkları (Özvektör)
        const W = Array(n).fill(0); // Ağırlık vektörü
        for (let i = 0; i < n; i++) {
            let rowSum = 0;
            for (let j = 0; j < n; j++) {
                rowSum += A[i][j] / colSums[j];
            }
            W[i] = rowSum / n;
            this.weights[this.criteria[i].id] = W[i];
        }

        // Tutarlılık Analizi (Consistency Check)
        // A * W çarpım vektörü
        const AW = Array(n).fill(0);
        for (let i = 0; i < n; i++) {
            for (let j = 0; j < n; j++) {
                AW[i] += A[i][j] * W[j];
            }
        }

        // lambda_max (Maksimum özdeğer)
        let lambdaMax = 0;
        for (let i = 0; i < n; i++) {
            lambdaMax += AW[i] / (W[i] || 0.0001);
        }
        lambdaMax = lambdaMax / n;

        // Tutarlılık İndeksi (CI) ve Tutarlılık Oranı (CR)
        const CI = (lambdaMax - n) / (n - 1 || 1);
        const RI = this.saatyRI[n] || 1.49;
        this.consistencyRatio = RI === 0 ? 0.0 : CI / RI;
        this.isConsistent = this.consistencyRatio < 0.10;

        // UI Tutarlılık Bilgisini Güncelle
        const crValEl = document.getElementById('ahp-cr-value');
        const crBadgeEl = document.getElementById('ahp-cr-badge');
        const lang = AppState.currentLang;

        if (crValEl) crValEl.textContent = this.consistencyRatio.toFixed(4);
        if (crBadgeEl) {
            if (this.isConsistent) {
                crBadgeEl.className = 'badge';
                crBadgeEl.style.backgroundColor = 'var(--excel-green)';
                crBadgeEl.textContent = I18n.getText('ahpConsistent', lang);
            } else {
                crBadgeEl.className = 'badge badge-danger';
                crBadgeEl.style.backgroundColor = '#ef4444';
                crBadgeEl.textContent = I18n.getText('ahpInconsistent', lang);
            }
        }

        // --- 2. TOPSIS HESAPLAMA MOTORU ---
        const m = this.alternatives.length;
        if (m < 2) return;

        // Adım 1: Karar Matrisi Vektör Normalizasyonu
        // Sütunların kareler toplamının karekökü (paydalar)
        const colNorms = {};
        this.criteria.forEach(crit => {
            let sumSq = 0;
            this.alternatives.forEach(alt => {
                const score = this.topsisMatrix[alt.id][crit.id] || 0;
                sumSq += score * score;
            });
            colNorms[crit.id] = Math.sqrt(sumSq) || 0.0001;
        });

        // Adım 2: Ağırlıklı Normalize Karar Matrisi
        const V = {}; // Ağırlıklı normalize puanlar: V[altId][critId]
        this.alternatives.forEach(alt => {
            V[alt.id] = {};
            this.criteria.forEach(crit => {
                const score = this.topsisMatrix[alt.id][crit.id] || 0;
                const weight = this.weights[crit.id] || 0;
                V[alt.id][crit.id] = (score / colNorms[crit.id]) * weight;
            });
        });

        // Adım 3: İdeal (A*) ve Negatif İdeal (A-) Çözümlerin Belirlenmesi
        const idealStar = {};
        const idealMinus = {};

        this.criteria.forEach(crit => {
            const critScores = this.alternatives.map(alt => V[alt.id][crit.id]);
            if (crit.direction === 'benefit') {
                idealStar[crit.id] = Math.max(...critScores);
                idealMinus[crit.id] = Math.min(...critScores);
            } else {
                idealStar[crit.id] = Math.min(...critScores);
                idealMinus[crit.id] = Math.max(...critScores);
            }
        });

        // Adım 4: İdeal ve Negatif İdeal Noktalara Olan Uzaklıklar (S* ve S-)
        // Adım 5: Göreli Yakınlık Katsayısı (C*)
        this.closeness = [];
        this.alternatives.forEach(alt => {
            let sumSqStar = 0;
            let sumSqMinus = 0;

            this.criteria.forEach(crit => {
                const v = V[alt.id][crit.id];
                const diffStar = v - idealStar[crit.id];
                const diffMinus = v - idealMinus[crit.id];
                sumSqStar += diffStar * diffStar;
                sumSqMinus += diffMinus * diffMinus;
            });

            const sStar = Math.sqrt(sumSqStar) || 0.0001;
            const sMinus = Math.sqrt(sumSqMinus);
            const cStar = sMinus / (sStar + sMinus);

            this.closeness.push({
                id: alt.id,
                name: alt.name,
                score: cStar
            });
        });

        // Alternatifleri yakınlık katsayısına (C*) göre sırala (azalan sırada)
        this.closeness.sort((a, b) => b.score - a.score);

        // Grafikleri Çiz
        this.drawCharts();
    },

    /**
     * Canvas Grafiklerini Çiz
     */
    drawCharts() {
        const critLabels = this.criteria.map(c => c.name.split(' ')[0]); // Kısa ad al
        const weightVals = this.criteria.map(c => this.weights[c.id] || 0);

        this.drawRadarChart('canvas-ahp-radar', critLabels, weightVals);

        const altLabels = this.closeness.map(c => c.name);
        const altScores = this.closeness.map(c => c.score);

        this.drawHorizontalBarChart('canvas-topsis-bar', altLabels, altScores);
    },

    /**
     * AHP Kriter Ağırlıkları Radar Grafiği (Native Canvas)
     */
    drawRadarChart(canvasId, labels, values) {
        const canvas = document.getElementById(canvasId);
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const numVar = labels.length;
        if (numVar === 0) return;

        // 3 kriterden az ise radar yerine düz bar çiz
        if (numVar < 3) {
            this.drawHorizontalBarChart(canvasId, labels, values, '#22d3ee');
            return;
        }

        const cx = canvas.width / 2;
        const cy = canvas.height / 2 + 10; // Etiketlere yer bırakmak için aşağı kaydır
        const r = Math.min(cx, cy) * 0.65;

        // Dairesel/Poligonal arka plan
        const numLevels = 4;
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.08)';
        ctx.lineWidth = 1;
        for (let j = 1; j <= numLevels; j++) {
            const levelRadius = r * (j / numLevels);
            ctx.beginPath();
            for (let i = 0; i < numVar; i++) {
                const angle = (i * 2 * Math.PI) / numVar - Math.PI / 2;
                const x = cx + levelRadius * Math.cos(angle);
                const y = cy + levelRadius * Math.sin(angle);
                if (i === 0) ctx.moveTo(x, y);
                else ctx.lineTo(x, y);
            }
            ctx.closePath();
            ctx.stroke();
        }

        // Eksen çizgileri ve etiketler
        ctx.beginPath();
        for (let i = 0; i < numVar; i++) {
            const angle = (i * 2 * Math.PI) / numVar - Math.PI / 2;
            const x = cx + r * Math.cos(angle);
            const y = cy + r * Math.sin(angle);
            
            // Eksen
            ctx.moveTo(cx, cy);
            ctx.lineTo(x, y);

            // Yazı ayarları
            ctx.fillStyle = '#94a3b8';
            ctx.font = '10px Inter, sans-serif';
            ctx.textAlign = Math.abs(Math.cos(angle)) < 0.1 ? 'center' : (Math.cos(angle) > 0 ? 'left' : 'right');
            ctx.textBaseline = Math.abs(Math.sin(angle)) < 0.1 ? 'middle' : (Math.sin(angle) > 0 ? 'top' : 'bottom');

            // Etiket pozisyonu
            const labelX = cx + (r + 10) * Math.cos(angle);
            const labelY = cy + (r + 10) * Math.sin(angle);
            ctx.fillText(labels[i], labelX, labelY);
        }
        ctx.stroke();

        // Ağırlık Poligonu (Dolu)
        const maxVal = Math.max(...values, 0.0001);
        ctx.strokeStyle = '#22d3ee'; // cyan
        ctx.fillStyle = 'rgba(34, 211, 238, 0.2)';
        ctx.lineWidth = 2;
        ctx.beginPath();
        for (let i = 0; i < numVar; i++) {
            const angle = (i * 2 * Math.PI) / numVar - Math.PI / 2;
            const valRadius = r * (values[i] / maxVal);
            const x = cx + valRadius * Math.cos(angle);
            const y = cy + valRadius * Math.sin(angle);
            if (i === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        }
        ctx.closePath();
        ctx.fill();
        ctx.stroke();

        // Nokta çizimleri
        ctx.fillStyle = '#22d3ee';
        for (let i = 0; i < numVar; i++) {
            const angle = (i * 2 * Math.PI) / numVar - Math.PI / 2;
            const valRadius = r * (values[i] / maxVal);
            const x = cx + valRadius * Math.cos(angle);
            const y = cy + valRadius * Math.sin(angle);
            ctx.beginPath();
            ctx.arc(x, y, 3, 0, 2 * Math.PI);
            ctx.fill();
        }
    },

    /**
     * TOPSIS Sonuçları Yatay Bar Grafiği (Native Canvas)
     */
    drawHorizontalBarChart(canvasId, labels, values, color = '#10b981') {
        const canvas = document.getElementById(canvasId);
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const n = labels.length;
        if (n === 0) return;

        const padding = { top: 15, right: 45, bottom: 15, left: 80 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        const barHeight = Math.min(height / n * 0.6, 22);
        const gap = (height - barHeight * n) / (n - 1 || 1);

        const maxVal = Math.max(...values, 1.0); // C* 0-1 arasındadır

        ctx.font = '10px Inter, sans-serif';
        for (let i = 0; i < n; i++) {
            const val = values[i] || 0;
            const label = labels[i];

            const y = padding.top + i * (barHeight + gap);
            const w = (val / maxVal) * width;

            // Arka Plan Kanalı
            ctx.fillStyle = 'rgba(255, 255, 255, 0.03)';
            ctx.fillRect(padding.left, y, width, barHeight);

            // Dolu Bar
            ctx.fillStyle = color;
            ctx.fillRect(padding.left, y, w, barHeight);

            // Alternatif Adı (Sol tarafta sağa hizalı)
            ctx.fillStyle = '#cbd5e1';
            ctx.textAlign = 'right';
            ctx.textBaseline = 'middle';
            ctx.fillText(label, padding.left - 8, y + barHeight / 2);

            // Skor Değeri (Barın sağında sola hizalı)
            ctx.fillStyle = '#ffffff';
            ctx.textAlign = 'left';
            ctx.fillText(val.toFixed(4), padding.left + w + 5, y + barHeight / 2);
        }
    },

    /**
     * Sonuçları Excel Olarak Çalışır Formüllerle İhraç Et
     */
    async exportToExcel() {
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', AppState.currentLang));
            return;
        }

        try {
            const lang = AppState.currentLang;
            const defaultName = 'AHP_TOPSIS_Karar_Raporu.xlsx';

            const filePath = window.electronAPI.saveFile 
                ? await window.electronAPI.saveFile(defaultName)
                : null;

            if (!filePath) return;

            const response = await window.electronAPI.exportSpecializedReport(
                'decision-wizard',
                filePath,
                {
                    criteria: this.criteria,
                    alternatives: this.alternatives,
                    ahpMatrix: this.ahpMatrix,
                    ahpWeights: this.ahpWeights,
                    cr: this.cr,
                    topsisScores: this.topsisScores
                },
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

// Global export for HTML inline event listeners
window.DecisionWizard = DecisionWizard;
if (typeof module !== 'undefined') {
    module.exports = DecisionWizard;
}
