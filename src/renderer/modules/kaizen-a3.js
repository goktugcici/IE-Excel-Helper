// IE-Excel Pro v3.3 — Kaizen A3 Problem Çözme Sihirbazı Modülü
// 5-Neden (5-Whys), Balık Kılçığı (Ishikawa 6M) Canvas Çizimi ve Toyota A3 Excel Raporu

const KaizenA3 = {
    // 1. Problem ve Arka Plan Bilgileri
    meta: {
        dept: 'CNC İşleme Hattı #2',
        leader: 'Kaizen Takımı A',
        problem: 'Mil tornalama işleminde ölçü sapması nedeniyle hurda oranı %4.8 seviyesine çıktı (Tolerans dışı çap hatası).',
        target: 'Hurda oranını %4.8\'den %0.8 altına indirmek ve standart bağlama prosedürü oluşturmak.'
    },

    // 2. 5-Neden Kök Neden Zinciri
    fiveWhys: [
        'Parça bağlama sırasında salgı oluşuyor.',
        'Ayna çeneleri eşit torkla sıkılmıyor.',
        'Operatörler tork anahtarı yerine standart alyan kullanıyor.',
        'Tezgah başında kalibre edilmiş tork anahtarı bulunmuyor.',
        'Takım/aparat standardizasyonu ve görsel kontrol panosu tanımlanmamış.'
    ],

    // 3. 6M Balık Kılçığı Nedenleri
    causes: [
        { id: 'c1', category: 'man', text: 'Operatör tork torklama farkındalığı düşük' },
        { id: 'c2', category: 'machine', text: 'Ayna çenelerinde aşınma ve boşluk' },
        { id: 'c3', category: 'method', text: 'Standart bağlama talimatı eksik' },
        { id: 'c4', category: 'material', text: 'Hammadde sertlik dalgalanması' },
        { id: 'c5', category: 'measurement', text: 'Mikrometre kalibrasyon periyodu gecikmiş' },
        { id: 'c6', category: 'environment', text: 'Gece vardiyasında yetersiz aydınlatma' }
    ],

    // 4. 5W1H Karşı Önlemler ve Aksiyon Planı
    actions: [
        { id: 'a1', task: 'Tezgahlara kalibre edilmiş tork anahtarı temini ve sabitlenmesi', who: 'Bakım Md.', when: '25.10.2026', status: 'done' },
        { id: 'a2', task: 'Tek Nokta Dersi (OPL) hazırlanması ve operatör eğitimi', who: 'Kalite Müh.', when: '28.10.2026', status: 'in_progress' },
        { id: 'a3', task: 'Haftalık ayna çene aşınma kontrol formu oluşturulması', who: 'Üretim Şefi', when: '05.11.2026', status: 'pending' },
        { id: 'a4', task: 'Hurda oranı takibi ve Cp/Cpk yetenek analizi doğrulaması', who: 'Kaizen Lideri', when: '15.11.2026', status: 'pending' }
    ],

    // Kategori Tanımları
    categories: {
        man: { nameTR: 'İnsan', nameEN: 'Man', color: '#38bdf8' },
        machine: { nameTR: 'Makine', nameEN: 'Machine', color: '#f87171' },
        method: { nameTR: 'Metot', nameEN: 'Method', color: '#fbbf24' },
        material: { nameTR: 'Malzeme', nameEN: 'Material', color: '#34d399' },
        measurement: { nameTR: 'Ölçüm', nameEN: 'Measurement', color: '#a78bfa' },
        environment: { nameTR: 'Çevre', nameEN: 'Environment', color: '#fb923c' }
    },

    /**
     * Modülü Başlat
     */
    init() {
        // Form Girdilerini Bağla
        const deptInput = document.getElementById('a3-dept');
        if (deptInput) {
            deptInput.addEventListener('input', (e) => { this.meta.dept = e.target.value; });
        }

        const leaderInput = document.getElementById('a3-leader');
        if (leaderInput) {
            leaderInput.addEventListener('input', (e) => { this.meta.leader = e.target.value; });
        }

        const problemInput = document.getElementById('a3-problem');
        if (problemInput) {
            problemInput.addEventListener('input', (e) => { 
                this.meta.problem = e.target.value;
                this.drawFishbone();
            });
        }

        const targetInput = document.getElementById('a3-target');
        if (targetInput) {
            targetInput.addEventListener('input', (e) => { this.meta.target = e.target.value; });
        }

        // 5-Whys Girdilerini Bağla
        for (let i = 1; i <= 5; i++) {
            const whyEl = document.getElementById(`a3-why-${i}`);
            if (whyEl) {
                whyEl.addEventListener('input', (e) => {
                    this.fiveWhys[i - 1] = e.target.value;
                });
            }
        }

        // Kök Neden Ekle Butonu
        const addCauseBtn = document.getElementById('btn-add-a3-cause');
        if (addCauseBtn) {
            addCauseBtn.addEventListener('click', () => this.addCause());
        }

        const causeInput = document.getElementById('a3-cause-text');
        if (causeInput) {
            causeInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addCause();
            });
        }

        // Aksiyon Ekle Butonu
        const addActionBtn = document.getElementById('btn-add-a3-action');
        if (addActionBtn) {
            addActionBtn.addEventListener('click', () => this.addAction());
        }

        const actionInput = document.getElementById('a3-action-task');
        if (actionInput) {
            actionInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addAction();
            });
        }

        // Excel Export Butonu
        const exportBtn = document.getElementById('btn-export-a3-xlsx');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        // İlk render ve çizim
        this.render();
    },

    /**
     * Dil Güncelleme
     */
    updateLanguage() {
        this.render();
    },

    /**
     * Kök Neden Ekle
     */
    addCause() {
        const catSelect = document.getElementById('a3-cause-cat');
        const textInput = document.getElementById('a3-cause-text');
        if (!catSelect || !textInput) return;

        const category = catSelect.value;
        const text = textInput.value.trim();
        const lang = AppState.currentLang;

        if (!text) {
            Toast.error(lang === 'TR' ? 'Lütfen bir kök neden açıklaması girin.' : 'Please enter a root cause description.');
            return;
        }

        const id = 'cause_' + Date.now();
        this.causes.push({ id, category, text });

        textInput.value = '';
        textInput.focus();

        Toast.success(lang === 'TR' ? 'Kök neden eklendi.' : 'Root cause added.');
        this.render();
    },

    /**
     * Kök Neden Sil
     */
    deleteCause(id) {
        this.causes = this.causes.filter(c => c.id !== id);
        this.render();
    },

    /**
     * Aksiyon Ekle
     */
    addAction() {
        const taskInput = document.getElementById('a3-action-task');
        const whoInput = document.getElementById('a3-action-who');
        const whenInput = document.getElementById('a3-action-when');
        if (!taskInput || !whoInput || !whenInput) return;

        const task = taskInput.value.trim();
        const who = whoInput.value.trim() || '-';
        const when = whenInput.value.trim() || '-';
        const lang = AppState.currentLang;

        if (!task) {
            Toast.error(lang === 'TR' ? 'Lütfen yapılacak aksiyonu girin.' : 'Please enter the action task.');
            return;
        }

        const id = 'act_' + Date.now();
        this.actions.push({ id, task, who, when, status: 'pending' });

        taskInput.value = '';
        whoInput.value = '';
        whenInput.value = '';
        taskInput.focus();

        Toast.success(lang === 'TR' ? 'Aksiyon eklendi.' : 'Action added.');
        this.render();
    },

    /**
     * Aksiyon Sil
     */
    deleteAction(id) {
        this.actions = this.actions.filter(a => a.id !== id);
        this.render();
    },

    /**
     * Aksiyon Durumunu Güncelle
     */
    updateActionStatus(id, status) {
        const action = this.actions.find(a => a.id === id);
        if (action) {
            action.status = status;
            this.calculateKpis();
        }
    },

    /**
     * KPI Hesaplamaları
     */
    calculateKpis() {
        const total = this.actions.length;
        const done = this.actions.filter(a => a.status === 'done').length;
        const rate = total > 0 ? Math.round((done / total) * 100) : 0;

        const compEl = document.getElementById('a3-kpi-completion');
        const totalEl = document.getElementById('a3-kpi-total');

        if (compEl) compEl.textContent = `${rate}%`;
        if (totalEl) totalEl.textContent = `${total}`;
    },

    /**
     * Arayüzü Çiz ve Güncelle
     */
    render() {
        const lang = AppState.currentLang;

        // 1. Kök Neden Rozetleri Listesi
        const causesContainer = document.getElementById('a3-causes-list');
        if (causesContainer) {
            if (this.causes.length === 0) {
                causesContainer.innerHTML = `<span style="color:var(--text-secondary); font-size:0.8rem;">Henüz kök neden eklenmedi.</span>`;
            } else {
                causesContainer.innerHTML = this.causes.map(c => {
                    const catInfo = this.categories[c.category] || { nameTR: c.category, nameEN: c.category, color: '#94a3b8' };
                    const catName = lang === 'TR' ? catInfo.nameTR : catInfo.nameEN;
                    return `
                        <div style="display:inline-flex; align-items:center; gap:6px; background:rgba(255,255,255,0.03); border:1px solid var(--border-color); border-left:3px solid ${catInfo.color}; padding:4px 8px; border-radius:6px; font-size:0.8rem;">
                            <strong style="color:${catInfo.color}; font-size:0.75rem;">${catName}:</strong>
                            <span>${c.text}</span>
                            <button style="background:transparent; border:none; color:var(--text-secondary); cursor:pointer; font-size:12px; margin-left:4px;" onclick="KaizenA3.deleteCause('${c.id}')">&times;</button>
                        </div>
                    `;
                }).join('');
            }
        }

        // 2. Aksiyon Tablosu
        const tbody = document.getElementById('a3-actions-tbody');
        if (tbody) {
            if (this.actions.length === 0) {
                tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; color:var(--text-secondary); padding:10px;">Henüz aksiyon girilmedi.</td></tr>`;
            } else {
                tbody.innerHTML = this.actions.map((act, idx) => `
                    <tr>
                        <td style="text-align: center; font-weight: 500;">${idx + 1}</td>
                        <td style="font-weight: 600;">${act.task}</td>
                        <td>${act.who}</td>
                        <td style="font-family: var(--font-mono); font-size: 0.8rem;">${act.when}</td>
                        <td style="text-align: center;">
                            <select class="form-input mini" style="width: auto; padding: 2px 6px; font-size: 0.75rem; margin: 0 auto; display: block;" onchange="KaizenA3.updateActionStatus('${act.id}', this.value)">
                                <option value="pending" ${act.status === 'pending' ? 'selected' : ''}>${I18n.getText('a3StatusPending', lang)}</option>
                                <option value="in_progress" ${act.status === 'in_progress' ? 'selected' : ''}>${I18n.getText('a3StatusProgress', lang)}</option>
                                <option value="done" ${act.status === 'done' ? 'selected' : ''}>${I18n.getText('a3StatusDone', lang)}</option>
                            </select>
                        </td>
                        <td style="text-align: center;">
                            <button class="btn btn-close-modal" style="position:static; padding: 2px 6px; background:transparent; border:none; color:var(--text-secondary);" onclick="KaizenA3.deleteAction('${act.id}')">&times;</button>
                        </td>
                    </tr>
                `).join('');
            }
        }

        // 3. KPI ve Balık Kılçığı
        this.calculateKpis();
        this.drawFishbone();
    },

    /**
     * Balık Kılçığı (Ishikawa) Canvas Çizimi
     */
    drawFishbone() {
        const canvas = document.getElementById('canvas-a3-fishbone');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const w = canvas.width;
        const h = canvas.height;
        const lang = AppState.currentLang;

        // Koordinatlar
        const spineY = h / 2;
        const headX = w - 100;
        const tailX = 40;

        // 1. Ana Omurga Çizgisi
        ctx.strokeStyle = '#38bdf8';
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.moveTo(tailX, spineY);
        ctx.lineTo(headX, spineY);
        ctx.stroke();

        // 2. Balık Başı (Problem Kutusu - Üçgen / Kutu)
        ctx.fillStyle = 'rgba(239, 68, 68, 0.15)';
        ctx.strokeStyle = '#ef4444';
        ctx.lineWidth = 2;
        
        ctx.beginPath();
        ctx.moveTo(headX, spineY - 35);
        ctx.lineTo(w - 10, spineY);
        ctx.lineTo(headX, spineY + 35);
        ctx.closePath();
        ctx.fill();
        ctx.stroke();

        // Balık başı içi yazı (Problem Başlığı)
        ctx.fillStyle = '#ffffff';
        ctx.font = 'bold 9px Inter, sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText('PROBLEM', headX + 35, spineY - 10);
        ctx.font = '8px Inter, sans-serif';
        ctx.fillStyle = '#fca5a5';
        ctx.fillText('KUSUR / HATA', headX + 35, spineY + 6);

        // Kuyruk Fin Çizimi
        ctx.strokeStyle = 'rgba(255,255,255,0.2)';
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(tailX, spineY);
        ctx.lineTo(tailX - 25, spineY - 30);
        ctx.moveTo(tailX, spineY);
        ctx.lineTo(tailX - 25, spineY + 30);
        ctx.stroke();

        // 3. 6M Ana Kılçıklar
        // Üst Kılçıklar: Man (İnsan), Machine (Makine), Method (Metot)
        // Alt Kılçıklar: Material (Malzeme), Measurement (Ölçüm), Environment (Çevre)
        const topCats = ['man', 'machine', 'method'];
        const bottomCats = ['material', 'measurement', 'environment'];

        const boneSpacing = (headX - tailX - 60) / 3;

        // Üst kılçıkları çiz (Açılı: 60 derece sola eğik)
        topCats.forEach((catKey, i) => {
            const rootX = tailX + 40 + i * boneSpacing;
            const topX = rootX - 45;
            const topY = spineY - 75;

            const catInfo = this.categories[catKey];
            const catName = lang === 'TR' ? catInfo.nameTR : catInfo.nameEN;

            // Ana Kılçık Çizgisi
            ctx.strokeStyle = catInfo.color;
            ctx.lineWidth = 2;
            ctx.beginPath();
            ctx.moveTo(rootX, spineY);
            ctx.lineTo(topX, topY);
            ctx.stroke();

            // Kategori Kutusu
            ctx.fillStyle = 'rgba(15, 23, 42, 0.85)';
            ctx.fillRect(topX - 35, topY - 18, 70, 18);
            ctx.strokeStyle = catInfo.color;
            ctx.lineWidth = 1;
            ctx.strokeRect(topX - 35, topY - 18, 70, 18);

            ctx.fillStyle = catInfo.color;
            ctx.font = 'bold 8.5px Inter, sans-serif';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(catName, topX, topY - 9);

            // Alt Nedenleri Çiz (Yatay küçük dallar)
            const catCauses = this.causes.filter(c => c.category === catKey);
            catCauses.slice(0, 2).forEach((cause, idx) => {
                const branchStartX = rootX - 22 * (idx + 1);
                const branchStartY = spineY - 35 * (idx + 0.8);
                const branchEndX = branchStartX - 35;

                ctx.strokeStyle = 'rgba(255, 255, 255, 0.3)';
                ctx.lineWidth = 1;
                ctx.beginPath();
                ctx.moveTo(branchStartX, branchStartY);
                ctx.lineTo(branchEndX, branchStartY);
                ctx.stroke();

                ctx.fillStyle = '#cbd5e1';
                ctx.font = '7.5px Inter, sans-serif';
                ctx.textAlign = 'right';
                ctx.textBaseline = 'middle';
                let shortText = cause.text;
                if (shortText.length > 14) shortText = shortText.substring(0, 13) + '..';
                ctx.fillText(shortText, branchEndX - 2, branchStartY);
            });
        });

        // Alt kılçıkları çiz (Açılı: 60 derece sola eğik)
        bottomCats.forEach((catKey, i) => {
            const rootX = tailX + 40 + i * boneSpacing;
            const botX = rootX - 45;
            const botY = spineY + 75;

            const catInfo = this.categories[catKey];
            const catName = lang === 'TR' ? catInfo.nameTR : catInfo.nameEN;

            // Ana Kılçık Çizgisi
            ctx.strokeStyle = catInfo.color;
            ctx.lineWidth = 2;
            ctx.beginPath();
            ctx.moveTo(rootX, spineY);
            ctx.lineTo(botX, botY);
            ctx.stroke();

            // Kategori Kutusu
            ctx.fillStyle = 'rgba(15, 23, 42, 0.85)';
            ctx.fillRect(botX - 40, botY, 80, 18);
            ctx.strokeStyle = catInfo.color;
            ctx.lineWidth = 1;
            ctx.strokeRect(botX - 40, botY, 80, 18);

            ctx.fillStyle = catInfo.color;
            ctx.font = 'bold 8.5px Inter, sans-serif';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(catName, botX, botY + 9);

            // Alt Nedenleri Çiz
            const catCauses = this.causes.filter(c => c.category === catKey);
            catCauses.slice(0, 2).forEach((cause, idx) => {
                const branchStartX = rootX - 22 * (idx + 1);
                const branchStartY = spineY + 35 * (idx + 0.8);
                const branchEndX = branchStartX - 35;

                ctx.strokeStyle = 'rgba(255, 255, 255, 0.3)';
                ctx.lineWidth = 1;
                ctx.beginPath();
                ctx.moveTo(branchStartX, branchStartY);
                ctx.lineTo(branchEndX, branchStartY);
                ctx.stroke();

                ctx.fillStyle = '#cbd5e1';
                ctx.font = '7.5px Inter, sans-serif';
                ctx.textAlign = 'right';
                ctx.textBaseline = 'middle';
                let shortText = cause.text;
                if (shortText.length > 14) shortText = shortText.substring(0, 13) + '..';
                ctx.fillText(shortText, branchEndX - 2, branchStartY);
            });
        });
    },

    /**
     * Toyota A3 Standart Excel Raporunu İhraç Et
     */
    async exportToExcel() {
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', AppState.currentLang));
            return;
        }

        try {
            const lang = AppState.currentLang;
            const defaultName = 'Kaizen_A3_Problem_Cozme_Raporu.xlsx';

            const filePath = window.electronAPI.saveFile 
                ? await window.electronAPI.saveFile(defaultName)
                : null;

            if (!filePath) return;

            const response = await window.electronAPI.exportSpecializedReport(
                'kaizen-a3',
                filePath,
                {
                    meta: this.meta,
                    fiveWhys: this.fiveWhys,
                    causes: this.causes,
                    categories: this.categories,
                    actions: this.actions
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

// Global export for window & Node module test suite
window.KaizenA3 = KaizenA3;
if (typeof module !== 'undefined') {
    module.exports = KaizenA3;
}
