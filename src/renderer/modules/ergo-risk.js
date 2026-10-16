// IE-Excel Pro v2.0 — Ergonomik Risk Analizörü (RULA & REBA) Modülü
const ErgoRisk = {
    currentMethod: 'rula', // 'rula' veya 'reba'
    score: 1,

    init() {
        const selButtons = document.querySelectorAll('.ergo-sel-btn');
        selButtons.forEach(btn => {
            btn.addEventListener('click', () => {
                selButtons.forEach(b => b.classList.remove('active'));
                btn.classList.add('active');
                
                const method = btn.getAttribute('data-ergo');
                this.switchMethod(method);
            });
        });

        // Event listeners for select/checkbox changes to calculate in real-time
        document.querySelectorAll('.ergo-select, .ergo-checkbox').forEach(el => {
            el.addEventListener('change', () => this.calculate());
        });

        const downloadBtn = document.getElementById('btn-ergo-download-xlsx');
        if (downloadBtn) {
            downloadBtn.addEventListener('click', () => this.downloadAsXlsx());
        }

        this.switchMethod('rula');
    },

    switchMethod(method) {
        this.currentMethod = method;
        
        const rulaForm = document.getElementById('rula-form');
        const rebaForm = document.getElementById('reba-form');
        const inputTitle = document.getElementById('ergo-input-title');

        if (method === 'rula') {
            if (rulaForm) rulaForm.classList.remove('hidden');
            if (rebaForm) rebaForm.classList.add('hidden');
            if (inputTitle) inputTitle.textContent = 'RULA Duruş Parametre Girişleri';
        } else {
            if (rulaForm) rulaForm.classList.add('hidden');
            if (rebaForm) rebaForm.classList.remove('hidden');
            if (inputTitle) inputTitle.textContent = 'REBA Duruş Parametre Girişleri';
        }

        this.calculate();
    },

    // Standard RULA Table A [upperArm 1-6][lowerArm 1-3][wrist 1-4][wristTwist 1-2]
    lookupRulaTableA(upperArm, lowerArm, wrist, wristTwist) {
        const tableA = [
            // Upper Arm 1
            [
                [[1, 2], [2, 2], [2, 3], [3, 3]],
                [[2, 2], [2, 2], [3, 3], [3, 3]],
                [[2, 3], [3, 3], [3, 3], [4, 4]]
            ],
            // Upper Arm 2
            [
                [[2, 3], [3, 3], [3, 4], [4, 4]],
                [[3, 3], [3, 3], [3, 4], [4, 4]],
                [[3, 4], [4, 4], [4, 4], [5, 5]]
            ],
            // Upper Arm 3
            [
                [[3, 3], [4, 4], [4, 4], [5, 5]],
                [[3, 4], [4, 4], [4, 4], [5, 5]],
                [[4, 4], [4, 5], [5, 5], [5, 6]]
            ],
            // Upper Arm 4
            [
                [[4, 4], [4, 5], [5, 5], [6, 6]],
                [[4, 4], [4, 5], [5, 5], [6, 6]],
                [[4, 4], [4, 5], [5, 5], [6, 6]]
            ],
            // Upper Arm 5
            [
                [[5, 5], [5, 6], [6, 7], [7, 7]],
                [[5, 6], [6, 6], [6, 7], [7, 7]],
                [[6, 6], [6, 7], [7, 7], [7, 8]]
            ],
            // Upper Arm 6
            [
                [[7, 7], [7, 7], [7, 8], [8, 9]],
                [[8, 8], [8, 8], [8, 9], [9, 9]],
                [[9, 9], [9, 9], [9, 9], [9, 9]]
            ]
        ];
        const u = Math.min(6, Math.max(1, upperArm)) - 1;
        const l = Math.min(3, Math.max(1, lowerArm)) - 1;
        const w = Math.min(4, Math.max(1, wrist)) - 1;
        const t = Math.min(2, Math.max(1, wristTwist)) - 1;
        return tableA[u][l][w][t];
    },

    // Standard RULA Table B [neck 1-6][trunk 1-6][legs 1-2]
    lookupRulaTableB(neck, trunk, legs) {
        const tableB = [
            // Neck 1
            [[1, 3], [2, 3], [3, 4], [5, 5], [6, 6], [7, 7]],
            // Neck 2
            [[2, 3], [2, 3], [4, 5], [5, 5], [6, 7], [7, 7]],
            // Neck 3
            [[3, 3], [3, 4], [4, 5], [5, 6], [6, 7], [7, 7]],
            // Neck 4
            [[5, 5], [5, 6], [6, 7], [7, 7], [7, 8], [8, 8]],
            // Neck 5
            [[7, 7], [7, 7], [7, 8], [8, 8], [8, 9], [9, 9]],
            // Neck 6
            [[8, 8], [8, 8], [8, 9], [9, 9], [9, 9], [9, 9]]
        ];
        const n = Math.min(6, Math.max(1, neck)) - 1;
        const tr = Math.min(6, Math.max(1, trunk)) - 1;
        const lg = Math.min(2, Math.max(1, legs)) - 1;
        return tableB[n][tr][lg];
    },

    // Standard RULA Table C (Wrist/Arm Score vs Neck/Trunk/Legs Score)
    lookupRulaTableC(wristArmScore, neckTrunkScore) {
        const tableC = [
            [1, 2, 3, 3, 4, 5, 5],
            [2, 2, 3, 4, 4, 5, 5],
            [3, 3, 3, 4, 4, 5, 6],
            [3, 3, 3, 4, 5, 6, 6],
            [4, 4, 4, 5, 6, 6, 7],
            [4, 4, 5, 6, 6, 7, 7],
            [5, 5, 6, 6, 7, 7, 7],
            [5, 5, 6, 7, 7, 7, 7]
        ];
        const row = Math.min(8, Math.max(1, wristArmScore)) - 1;
        const col = Math.min(7, Math.max(1, neckTrunkScore)) - 1;
        return tableC[row][col];
    },

    calculate() {
        if (this.currentMethod === 'rula') {
            this.calculateRula();
        } else {
            this.calculateReba();
        }

        this.drawGauge();
    },

    calculateRula() {
        // Group A: Arm & Wrist
        const upperArmBase = parseInt(document.getElementById('rula-upper-arm').value);
        const upperArmShoulder = document.getElementById('rula-upper-arm-shoulder').checked ? 1 : 0;
        const upperArmAbducted = document.getElementById('rula-upper-arm-abducted').checked ? 1 : 0;
        const upperArmSupported = document.getElementById('rula-upper-arm-supported').checked ? -1 : 0;
        const upperArmScore = Math.max(1, upperArmBase + upperArmShoulder + upperArmAbducted + upperArmSupported);

        const lowerArmBase = parseInt(document.getElementById('rula-lower-arm').value);
        const lowerArmMidline = document.getElementById('rula-lower-arm-midline').checked ? 1 : 0;
        const lowerArmScore = lowerArmBase + lowerArmMidline;

        const wristBase = parseInt(document.getElementById('rula-wrist').value);
        const wristRadial = document.getElementById('rula-wrist-radial').checked ? 1 : 0;
        const wristScore = wristBase + wristRadial;

        const wristTwistScore = parseInt(document.getElementById('rula-wrist-twist').value);

        // Group A Posture Score from Standard Table A
        const postureA = this.lookupRulaTableA(upperArmScore, lowerArmScore, wristScore, wristTwistScore);

        // Group A Muscle & Force
        const muscleA = parseInt(document.getElementById('rula-a-muscle').value);
        const forceA = parseInt(document.getElementById('rula-a-force').value);
        const wristArmScore = postureA + muscleA + forceA;

        // Group B: Neck, Trunk, Legs
        const neckBase = parseInt(document.getElementById('rula-neck').value);
        const neckTwist = document.getElementById('rula-neck-twist').checked ? 1 : 0;
        const neckSide = document.getElementById('rula-neck-side').checked ? 1 : 0;
        const neckScore = neckBase + neckTwist + neckSide;

        const trunkBase = parseInt(document.getElementById('rula-trunk').value);
        const trunkTwist = document.getElementById('rula-trunk-twist').checked ? 1 : 0;
        const trunkSide = document.getElementById('rula-trunk-side').checked ? 1 : 0;
        const trunkScore = trunkBase + trunkTwist + trunkSide;

        const legsScore = parseInt(document.getElementById('rula-legs').value);

        // Group B Posture Score from Standard Table B
        const postureB = this.lookupRulaTableB(neckScore, trunkScore, legsScore);

        // Group B Muscle & Force
        const muscleB = parseInt(document.getElementById('rula-b-muscle').value);
        const forceB = parseInt(document.getElementById('rula-b-force').value);
        const neckTrunkScore = postureB + muscleB + forceB;

        // Final RULA Score from Standard Table C
        const finalScore = this.lookupRulaTableC(wristArmScore, neckTrunkScore);
        this.score = finalScore;

        // Update UI
        document.getElementById('ergo-val-score').textContent = finalScore;
        this.updateRulaBadge(finalScore);
    },

    updateRulaBadge(score) {
        const badge = document.getElementById('ergo-val-badge');
        const instruction = document.getElementById('ergo-val-instruction');
        if (!badge || !instruction) return;

        badge.style.color = '#fff';

        if (score <= 2) {
            badge.textContent = 'Düşük Risk (1-2)';
            badge.style.backgroundColor = '#10b981'; // Green
            instruction.textContent = 'Duruş kabul edilebilir düzeydedir. Statik veya tekrarlı kalmıyorsa herhangi bir değişiklik gerekmez.';
        } else if (score <= 4) {
            badge.textContent = 'Orta Risk (3-4)';
            badge.style.backgroundColor = '#f59e0b'; // Yellow
            instruction.textContent = 'Sürecin incelenmesi ve yakın zamanda postür değişiklikleri planlanması gereklidir.';
        } else if (score <= 6) {
            badge.textContent = 'Yüksek Risk (5-6)';
            badge.style.backgroundColor = '#f97316'; // Orange
            instruction.textContent = 'Postür ve iş istasyonu tasarımı kısa sürede değiştirilmeli, ergonomik iyileştirme yapılmalıdır.';
        } else {
            badge.textContent = 'Çok Yüksek Risk (7)';
            badge.style.backgroundColor = '#ef4444'; // Red
            instruction.textContent = 'ACİL DURUM! Görev hemen durdurulmalı veya iş duruş tasarımı derhal değiştirilmelidir.';
        }
    },

    // Standard REBA Table A [trunk 1-5][neck 1-3][legs 1-4]
    lookupRebaTableA(trunk, neck, legs) {
        const tableA = [
            // Trunk 1
            [[1, 2, 3, 4], [2, 3, 4, 5], [3, 4, 5, 6]],
            // Trunk 2
            [[2, 3, 4, 5], [3, 4, 5, 6], [4, 5, 6, 7]],
            // Trunk 3
            [[3, 4, 5, 6], [4, 5, 6, 7], [5, 6, 7, 8]],
            // Trunk 4
            [[5, 6, 7, 8], [6, 7, 8, 9], [7, 8, 9, 9]],
            // Trunk 5
            [[6, 7, 8, 9], [7, 8, 9, 9], [8, 9, 9, 9]]
        ];
        const t = Math.min(5, Math.max(1, trunk)) - 1;
        const n = Math.min(3, Math.max(1, neck)) - 1;
        const l = Math.min(4, Math.max(1, legs)) - 1;
        return tableA[t][n][l];
    },

    // Standard REBA Table B [upperArm 1-6][lowerArm 1-2][wrist 1-3]
    lookupRebaTableB(upperArm, lowerArm, wrist) {
        const tableB = [
            // Upper 1
            [[1, 2, 2], [1, 2, 3]],
            // Upper 2
            [[1, 2, 3], [2, 3, 4]],
            // Upper 3
            [[3, 4, 5], [4, 5, 5]],
            // Upper 4
            [[4, 5, 5], [5, 6, 7]],
            // Upper 5
            [[6, 7, 8], [7, 8, 8]],
            // Upper 6
            [[7, 8, 8], [8, 9, 9]]
        ];
        const u = Math.min(6, Math.max(1, upperArm)) - 1;
        const l = Math.min(2, Math.max(1, lowerArm)) - 1;
        const w = Math.min(3, Math.max(1, wrist)) - 1;
        return tableB[u][l][w];
    },

    // Standard REBA Table C [scoreA 1-12][scoreB 1-12]
    lookupRebaTableC(scoreA, scoreB) {
        const tableC = [
            [1, 2, 3, 3, 4, 5, 6, 7, 7, 7, 7, 7],
            [1, 2, 3, 4, 4, 5, 6, 7, 7, 7, 7, 7],
            [2, 3, 3, 4, 5, 6, 7, 7, 8, 8, 8, 8],
            [3, 4, 4, 5, 6, 7, 8, 8, 9, 9, 9, 9],
            [4, 4, 4, 5, 6, 7, 8, 8, 9, 9, 9, 9],
            [6, 6, 6, 7, 8, 8, 9, 9, 10, 10, 10, 10],
            [7, 7, 7, 8, 9, 9, 9, 10, 10, 11, 11, 11],
            [8, 8, 8, 9, 10, 10, 10, 10, 10, 11, 11, 11],
            [9, 9, 9, 10, 10, 10, 11, 11, 11, 12, 12, 12],
            [10, 10, 10, 11, 11, 11, 11, 12, 12, 12, 12, 12],
            [11, 11, 11, 11, 12, 12, 12, 12, 12, 12, 12, 12],
            [12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12]
        ];
        const a = Math.min(12, Math.max(1, scoreA)) - 1;
        const b = Math.min(12, Math.max(1, scoreB)) - 1;
        return tableC[a][b];
    },

    calculateReba() {
        // Group A: Neck, Trunk, Legs
        const neckBase = parseInt(document.getElementById('reba-neck').value);
        const neckTwist = document.getElementById('reba-neck-twist').checked ? 1 : 0;
        const neckScore = neckBase + neckTwist;

        const trunkBase = parseInt(document.getElementById('reba-trunk').value);
        const trunkTwist = document.getElementById('reba-trunk-twist').checked ? 1 : 0;
        const trunkScore = trunkBase + trunkTwist;

        const legsBase = parseInt(document.getElementById('reba-legs').value);
        const legsBend30 = document.getElementById('reba-legs-bend-30').checked ? 1 : 0;
        const legsBend60 = document.getElementById('reba-legs-bend-60').checked ? 2 : 0;
        const legsScore = legsBase + Math.max(legsBend30, legsBend60);

        // Group A Posture Score (Standard REBA Table A)
        const postureA = this.lookupRebaTableA(trunkScore, neckScore, legsScore);

        // Group A Force
        const forceBase = parseInt(document.getElementById('reba-a-force').value);
        const forceSudden = document.getElementById('reba-a-force-sudden').checked ? 1 : 0;
        const scoreA = postureA + forceBase + forceSudden;

        // Group B: Arms & Wrists
        const upperArmBase = parseInt(document.getElementById('reba-upper-arm').value);
        const upperArmAbducted = document.getElementById('reba-upper-arm-abducted').checked ? 1 : 0;
        const upperArmRaised = document.getElementById('reba-upper-arm-raised').checked ? 1 : 0;
        const upperArmSupported = document.getElementById('reba-upper-arm-supported').checked ? -1 : 0;
        const upperArmScore = Math.max(1, upperArmBase + upperArmAbducted + upperArmRaised + upperArmSupported);

        const lowerArmScore = parseInt(document.getElementById('reba-lower-arm').value);

        const wristBase = parseInt(document.getElementById('reba-wrist').value);
        const wristRadial = document.getElementById('reba-wrist-radial').checked ? 1 : 0;
        const wristScore = wristBase + wristRadial;

        // Group B Posture Score (Standard REBA Table B)
        const postureB = this.lookupRebaTableB(upperArmScore, lowerArmScore, wristScore);

        // Group B Coupling & Activity
        const couplingScore = parseInt(document.getElementById('reba-b-coupling').value);
        
        let activityScore = 0;
        if (document.getElementById('reba-act-1').checked) activityScore += 1;
        if (document.getElementById('reba-act-2').checked) activityScore += 1;
        if (document.getElementById('reba-act-3').checked) activityScore += 1;

        const scoreB = postureB + couplingScore;

        // Final REBA Score from Table C + Activity Score
        const tableCScore = this.lookupRebaTableC(scoreA, scoreB);
        const finalScore = Math.min(15, Math.max(1, tableCScore + activityScore));
        this.score = finalScore;

        // Update UI
        document.getElementById('ergo-val-score').textContent = finalScore;
        this.updateRebaBadge(finalScore);
    },

    updateRebaBadge(score) {
        const badge = document.getElementById('ergo-val-badge');
        const instruction = document.getElementById('ergo-val-instruction');
        if (!badge || !instruction) return;

        badge.style.color = '#fff';

        if (score === 1) {
            badge.textContent = 'Kabul Edilebilir (1)';
            badge.style.backgroundColor = '#10b981'; // Green
            instruction.textContent = 'Duruş ideal durumdadır. Herhangi bir değişiklik veya önlem gerektirmez.';
        } else if (score <= 3) {
            badge.textContent = 'Düşük Risk (2-3)';
            badge.style.backgroundColor = '#84cc16'; // Light Green
            instruction.textContent = 'Risk seviyesi düşüktür. Önlem veya değişiklik yapılması gerekebilir fakat acil değildir.';
        } else if (score <= 7) {
            badge.textContent = 'Orta Risk (4-7)';
            badge.style.backgroundColor = '#f59e0b'; // Yellow
            instruction.textContent = 'Orta derecede ergonomik risk. Görevin detaylı incelenmesi ve düzeltici faaliyet planlanması gereklidir.';
        } else if (score <= 10) {
            badge.textContent = 'Yüksek Risk (8-10)';
            badge.style.backgroundColor = '#f97316'; // Orange
            instruction.textContent = 'Yüksek ergonomik risk. En kısa sürede ergonomik iyileştirme yapılmalı ve ekipmanlar düzenlenmelidir.';
        } else {
            badge.textContent = 'Çok Yüksek Risk (11+)';
            badge.style.backgroundColor = '#ef4444'; // Red
            instruction.textContent = 'Hemen müdahale edilmelidir! Çalışanın duruş ve yük kaldırma pozisyonları derhal değiştirilmelidir.';
        }
    },

    drawGauge() {
        const canvas = document.getElementById('canvas-ergo-gauge');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');

        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        
        const centerX = canvas.width / 2;
        const centerY = canvas.height - 15;
        const radius = 80;

        // 1. Kadran Renk Segmentlerini Çiz
        // 180 derecelik yarım daire (Math.PI'den 2*Math.PI'ye)
        const drawSegment = (startAngle, endAngle, color) => {
            ctx.strokeStyle = color;
            ctx.lineWidth = 14;
            ctx.lineCap = 'butt';
            ctx.beginPath();
            ctx.arc(centerX, centerY, radius, startAngle, endAngle);
            ctx.stroke();
        };

        const colors = ['#10b981', '#f59e0b', '#f97316', '#ef4444']; // Yeşil, Sarı, Turuncu, Kırmızı

        if (this.currentMethod === 'rula') {
            // RULA (1-7): Segmentler
            drawSegment(Math.PI, Math.PI + Math.PI * 0.28, colors[0]); // 1-2
            drawSegment(Math.PI + Math.PI * 0.28, Math.PI + Math.PI * 0.57, colors[1]); // 3-4
            drawSegment(Math.PI + Math.PI * 0.57, Math.PI + Math.PI * 0.85, colors[2]); // 5-6
            drawSegment(Math.PI + Math.PI * 0.85, 2 * Math.PI, colors[3]); // 7
        } else {
            // REBA (1-15): Segmentler
            drawSegment(Math.PI, Math.PI + Math.PI * 0.2, colors[0]); // 1-3
            drawSegment(Math.PI + Math.PI * 0.2, Math.PI + Math.PI * 0.46, colors[1]); // 4-7
            drawSegment(Math.PI + Math.PI * 0.46, Math.PI + Math.PI * 0.66, colors[2]); // 8-10
            drawSegment(Math.PI + Math.PI * 0.66, 2 * Math.PI, colors[3]); // 11-15
        }

        // 2. Skalayı ve Metinleri Ekle
        ctx.fillStyle = textColor;
        ctx.font = 'bold 10px sans-serif';
        ctx.textAlign = 'center';
        
        if (this.currentMethod === 'rula') {
            ctx.fillText('1', centerX - radius - 15, centerY);
            ctx.fillText('4', centerX, centerY - radius - 15);
            ctx.fillText('7', centerX + radius + 15, centerY);
        } else {
            ctx.fillText('1', centerX - radius - 15, centerY);
            ctx.fillText('8', centerX, centerY - radius - 15);
            ctx.fillText('15', centerX + radius + 15, centerY);
        }

        // 3. İbreyi (Needle) Çiz
        let targetScore = this.score;
        let maxScore = this.currentMethod === 'rula' ? 7 : 15;
        let minScore = 1;
        
        // Açıyı hesapla (Score min'den max'a gittikçe, açı PI'den 2*PI'ye gider)
        let percent = (targetScore - minScore) / (maxScore - minScore);
        if (percent < 0) percent = 0;
        if (percent > 1) percent = 1;
        
        const needleAngle = Math.PI + percent * Math.PI;

        ctx.strokeStyle = '#38bdf8'; // Açık mavi ibre
        ctx.lineWidth = 3.5;
        ctx.lineCap = 'round';
        
        ctx.beginPath();
        ctx.moveTo(centerX, centerY);
        ctx.lineTo(
            centerX + Math.cos(needleAngle) * (radius - 10),
            centerY + Math.sin(needleAngle) * (radius - 10)
        );
        ctx.stroke();

        // İbre göbeği
        ctx.fillStyle = '#0f172a';
        ctx.strokeStyle = '#38bdf8';
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.arc(centerX, centerY, 6, 0, 2 * Math.PI);
        ctx.fill();
        ctx.stroke();
    },

    buildMatrix() {
        const isRula = this.currentMethod === 'rula';
        const methodTitle = isRula ? 'RULA Ergonomik Risk Değerlendirme Raporu' : 'REBA Ergonomik Risk Değerlendirme Raporu';

        const badgeEl = document.getElementById('ergo-val-badge');
        const instructionEl = document.getElementById('ergo-val-instruction');
        const riskLevel = badgeEl ? badgeEl.textContent : '';
        const actionRequired = instructionEl ? instructionEl.textContent : '';

        const matrix = [
            [methodTitle, "", "", ""],
            ["Yöntem", isRula ? "RULA (Üst Uzuv / Masa Başı)" : "REBA (Tüm Vücut / Ayakta)", "", ""],
            ["Hesaplanan Risk Skoru", this.score, isRula ? "(Maks: 7)" : "(Maks: 15)", ""],
            ["Risk Düzeyi", riskLevel, "", ""],
            ["Önerilen Eylem / Aksiyon", actionRequired, "", ""],
            ["", "", "", ""],
            ["Duruş / Postür Parametresi", "Girilen Değer", "Açıklama / Durum", ""]
        ];

        if (isRula) {
            matrix.push(
                ["Üst Kol (Upper Arm)", document.getElementById('rula-upper-arm')?.value || 1, "Açı Derecesi", ""],
                ["Üst Kol Omuz / Kaçırma", document.getElementById('rula-upper-arm-shoulder')?.checked ? "Omuz Kalkık (+1)" : "Normal", "Düzeltme", ""],
                ["Alt Kol (Lower Arm)", document.getElementById('rula-lower-arm')?.value || 1, "Açı Derecesi", ""],
                ["Bilek (Wrist)", document.getElementById('rula-wrist')?.value || 1, "Açı Derecesi", ""],
                ["Bilek Burkulma (Twist)", document.getElementById('rula-wrist-twist')?.value || 1, "Burkulma Seviyesi", ""],
                ["A Grubu Kas Kullanımı", document.getElementById('rula-a-muscle')?.value || 0, "Statik/Tekrarlı", ""],
                ["A Grubu Yük / Kuvvet", document.getElementById('rula-a-force')?.value || 0, "Kuvvet Skoru", ""],
                ["Boyun (Neck)", document.getElementById('rula-neck')?.value || 1, "Açı Derecesi", ""],
                ["Gövde (Trunk)", document.getElementById('rula-trunk')?.value || 1, "Açı Derecesi", ""],
                ["Bacaklar (Legs)", document.getElementById('rula-legs')?.value || 1, "Destek Durumu", ""],
                ["B Grubu Kas Kullanımı", document.getElementById('rula-b-muscle')?.value || 0, "Statik/Tekrarlı", ""],
                ["B Grubu Yük / Kuvvet", document.getElementById('rula-b-force')?.value || 0, "Kuvvet Skoru", ""]
            );
        } else {
            matrix.push(
                ["Boyun (Neck)", document.getElementById('reba-neck')?.value || 1, "Açı Derecesi", ""],
                ["Gövde (Trunk)", document.getElementById('reba-trunk')?.value || 1, "Açı Derecesi", ""],
                ["Bacaklar (Legs)", document.getElementById('reba-legs')?.value || 1, "Destek Durumu", ""],
                ["A Grubu Kuvvet / Yük", document.getElementById('reba-a-force')?.value || 0, "Kuvvet Skoru", ""],
                ["Üst Kol (Upper Arm)", document.getElementById('reba-upper-arm')?.value || 1, "Açı Derecesi", ""],
                ["Alt Kol (Lower Arm)", document.getElementById('reba-lower-arm')?.value || 1, "Açı Derecesi", ""],
                ["Bilek (Wrist)", document.getElementById('reba-wrist')?.value || 1, "Açı Derecesi", ""],
                ["Kavrama (Coupling)", document.getElementById('reba-b-coupling')?.value || 0, "Kavrama Kalitesi", ""],
                ["Aktivite Skoru", (document.getElementById('reba-act-1')?.checked ? 1 : 0) + (document.getElementById('reba-act-2')?.checked ? 1 : 0) + (document.getElementById('reba-act-3')?.checked ? 1 : 0), "Statik/Tekrarlı/Dengesiz", ""]
            );
        }

        return matrix;
    },

    async downloadAsXlsx() {
        if (!AppState.isDesktop) {
            Toast.error("Bu özellik sadece masaüstü uygulamasında aktiftir.");
            return;
        }

        const matrix = this.buildMatrix();
        const defName = this.currentMethod === 'rula' ? 'rula_ergonomik_risk_raporu.xlsx' : 'reba_ergonomik_risk_raporu.xlsx';
        const filePath = await window.electronAPI.saveFile(defName);
        if (filePath) {
            Toast.success("Excel raporu hazırlanıyor...");
            const sheetName = this.currentMethod === 'rula' ? 'RULA Analizi' : 'REBA Analizi';
            const result = await window.electronAPI.writeFile(filePath, sheetName, matrix, AppState.currentLang);
            if (result.success) {
                Toast.success("Ergonomik Analiz Excel Raporu başarıyla kaydedildi!");
            } else {
                Toast.error("Dosya kaydedilemedi: " + result.error);
            }
        }
    }
};
