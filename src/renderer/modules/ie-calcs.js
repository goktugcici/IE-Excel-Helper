// IE-Excel Pro v2.0 — IE Hesaplayıcıları Modülü
const IeCalcs = {
    oeeData: {},
    eoqData: {},
    fcData: {},
    pertData: {},
    queueData: {},

    init() {
        const calcSelectors = document.querySelectorAll('.calc-sel-btn');
        const calcModules = document.querySelectorAll('.calc-module');

        calcSelectors.forEach(btn => {
            btn.addEventListener('click', () => {
                const calcId = btn.getAttribute('data-calc');
                
                // Gelişmiş hesaplayıcılar için Premium kontrolü
                const premiumCalcs = ['pert', 'queue', 'time-study', 'scheduling'];
                if (premiumCalcs.includes(calcId) && !AppState.isPremium) {
                    License.showPaywall('ie-calcs');
                    return;
                }

                calcSelectors.forEach(b => b.classList.remove('active'));
                calcModules.forEach(m => m.classList.add('hidden'));

                btn.classList.add('active');
                AppState.activeCalc = calcId;
                const calcEl = document.getElementById(`calc-${calcId}`);
                if (calcEl) calcEl.classList.remove('hidden');
                
                this.updateActiveOutput();
            });
        });

        // Setup forecast method toggle visibility
        const methodSel = document.getElementById('fc-method');
        if (methodSel) {
            methodSel.addEventListener('change', (e) => {
                const val = e.target.value;
                const nGroup = document.getElementById('fc-n-group');
                const alphaGroup = document.getElementById('fc-alpha-group');
                
                if (val === 'sma') {
                    if (nGroup) nGroup.classList.remove('hidden');
                    if (alphaGroup) alphaGroup.classList.add('hidden');
                } else if (val === 'es') {
                    if (nGroup) nGroup.classList.add('hidden');
                    if (alphaGroup) alphaGroup.classList.remove('hidden');
                } else if (val === 'lr') {
                    if (nGroup) nGroup.classList.add('hidden');
                    if (alphaGroup) alphaGroup.classList.add('hidden');
                }
                this.updateActiveOutput();
            });
        }

        // Setup scheduling rule toggle visibility
        const schRuleSel = document.getElementById('sch-rule');
        if (schRuleSel) {
            schRuleSel.addEventListener('change', (e) => {
                const val = e.target.value;
                const m2Header = document.getElementById('sch-m2-header');
                const rows = document.querySelectorAll('#sch-tasks-table tbody tr');
                
                rows.forEach(tr => {
                    const inputs = tr.querySelectorAll('input');
                    if (inputs.length >= 2) {
                        const m2Input = inputs[1];
                        if (val === 'johnson') {
                            m2Input.classList.remove('hidden');
                        } else {
                            m2Input.classList.add('hidden');
                        }
                    }
                });

                if (m2Header) {
                    if (val === 'johnson') {
                        m2Header.classList.remove('hidden');
                    } else {
                        m2Header.classList.add('hidden');
                    }
                }
                this.updateActiveOutput();
            });
        }

        const inputsList = [
            'oee-shift', 'oee-breaks', 'oee-breakdowns', 'oee-setup', 'oee-idling', 'oee-speed', 'oee-produced', 'oee-defects', 'oee-yield', 'oee-cycle',
            'eoq-d', 'eoq-s', 'eoq-h',
            'fc-p1', 'fc-p2', 'fc-p3', 'fc-p4', 'fc-n', 'fc-alpha',
            'pert-o-a', 'pert-m-a', 'pert-p-a',
            'pert-o-b', 'pert-m-b', 'pert-p-b',
            'pert-o-c', 'pert-m-c', 'pert-p-c',
            'pert-o-d', 'pert-m-d', 'pert-p-d',
            'q-lambda', 'q-mu', 'q-servers',
            'ts-o1', 'ts-o2', 'ts-o3', 'ts-o4', 'ts-o5', 'ts-o6', 'ts-o7', 'ts-o8',
            'ts-rating', 'ts-allowance', 'ts-confidence', 'ts-accuracy',
            'sch-p1-a', 'sch-p2-a', 'sch-d-a',
            'sch-p1-b', 'sch-p2-b', 'sch-d-b',
            'sch-p1-c', 'sch-p2-c', 'sch-d-c',
            'sch-p1-d', 'sch-p2-d', 'sch-d-d',
            'sch-rule'
        ];

        inputsList.forEach(id => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('input', () => {
                    this.updateActiveOutput();
                });
                el.addEventListener('change', () => {
                    this.updateActiveOutput();
                });
            }
        });

        const copyTsvBtn = document.getElementById('btn-copy-tsv');
        if (copyTsvBtn) {
            copyTsvBtn.addEventListener('click', () => {
                this.copyToExcel();
            });
        }

        const downloadXlsxBtn = document.getElementById('btn-download-xlsx');
        if (downloadXlsxBtn) {
            downloadXlsxBtn.addEventListener('click', () => {
                this.downloadAsXlsx();
            });
        }

        // Set default active tab
        AppState.activeCalc = 'oee';
        this.updateActiveOutput();
    },

    updateActiveOutput() {
        if (AppState.activeCalc === 'oee') this.calculateOee();
        if (AppState.activeCalc === 'eoq') this.calculateEoq();
        if (AppState.activeCalc === 'forecast') this.calculateForecast();
        if (AppState.activeCalc === 'pert') this.calculatePert();
        if (AppState.activeCalc === 'queue') this.calculateQueue();
        if (AppState.activeCalc === 'timestudy') this.calculateTimeStudy();
        if (AppState.activeCalc === 'scheduling') this.calculateScheduling();
    },

    calculateOee() {
        const shift = parseFloat(document.getElementById('oee-shift').value) || 0;
        const breaks = parseFloat(document.getElementById('oee-breaks').value) || 0;
        const breakdowns = parseFloat(document.getElementById('oee-breakdowns').value) || 0;
        const setup = parseFloat(document.getElementById('oee-setup').value) || 0;
        const idling = parseFloat(document.getElementById('oee-idling').value) || 0;
        const speed = parseFloat(document.getElementById('oee-speed').value) || 0;
        const cycle = parseFloat(document.getElementById('oee-cycle').value) || 0;
        const produced = parseFloat(document.getElementById('oee-produced').value) || 0;
        const defects = parseFloat(document.getElementById('oee-defects').value) || 0;
        const yieldLoss = parseFloat(document.getElementById('oee-yield').value) || 0;

        const netLoadingTime = shift - breaks;
        const downtime = breakdowns + setup;
        const runTime = netLoadingTime - downtime;
        const qualityLossCount = defects + yieldLoss;
        const goodParts = produced - qualityLossCount;

        const availability = netLoadingTime > 0 ? Math.max(0, Math.min(1, runTime / netLoadingTime)) : 0;
        const performance = runTime > 0 ? Math.max(0, Math.min(2, (produced * cycle) / (runTime * 60))) : 0;
        const quality = produced > 0 ? Math.max(0, Math.min(1, goodParts / produced)) : 0;
        const oee = availability * performance * quality;

        const setBar = (idLabel, idBar, val) => {
            const pct = Math.min(100, Math.max(0, val * 100)).toFixed(1);
            const lbl = document.getElementById(idLabel);
            if (lbl) lbl.textContent = `${pct}%`;
            const bar = document.getElementById(idBar);
            if (bar) bar.style.width = `${pct}%`;
        };

        setBar('lbl-oee-a', 'bar-oee-a', availability);
        setBar('lbl-oee-p', 'bar-oee-p', performance);
        setBar('lbl-oee-q', 'bar-oee-q', quality);
        setBar('lbl-oee-total', 'bar-oee-total', oee);

        // Draw loss breakdown stacked bar chart on Canvas
        this.drawOeeChart(shift, breaks, breakdowns, setup, idling + speed, (qualityLossCount * cycle) / 60, (goodParts * cycle) / 60);

        const dataMatrix = [
            ["OEE & 6 Büyük Kayıp Analiz Tablosu", "", ""],
            ["Parametre / Kayıp Türü", "Değer (Dk / Adet)", "Tanım / Açıklama"],
            ["Vardiya Süresi (Dakika)", shift, "Toplam planlanan mesai süresi"],
            ["Planlı Duruşlar (Dakika)", breaks, "Yemek molaları, planlı temizlik ve bakım"],
            ["Net Yükleme Süresi", "=B3-B4", "Üretim yapılması hedeflenen süre"],
            ["1. Ekipman Arızaları (Dakika)", breakdowns, "Arızalar nedeniyle oluşan plansız duruşlar"],
            ["2. Ayar ve Hazırlık (Dakika)", setup, "Kalıp değişimi, ayar süreleri"],
            ["Toplam Plansız Duruşlar", "=B6+B7", "Toplam kullanılabilirlik kayıpları"],
            ["Gerçek Çalışma Süresi", "=B5-B8", "Fiili makine çalışma süresi"],
            ["3. Küçük Duruşlar & Boşta Bekleme", idling, "Hafif tıkanmalar ve duraklamalar"],
            ["4. Düşük Hız Kaybı (Dakika)", speed, "Standart hızın altında çalışma kayıpları"],
            ["Toplam Performans Kayıpları", "=B10+B11", "Toplam hız/performans kayıpları (Dk)"],
            ["Standart Çevrim Süresi (sn/adet)", cycle, "Standart hızda bir adet ürünün çevrim süresi"],
            ["Toplam Üretim (adet)", produced, "Vardiyada üretilen toplam parça sayısı"],
            ["5. Proses Kusurları (adet)", defects, "Iskartaya ayrılan, hatalı ürünler"],
            ["6. Başlangıç & Ramp-up Kayıpları", yieldLoss, "Rejenerasyon ve ilk parça kayıpları"],
            ["Toplam Hatalı Ürün", "=B15+B16", "Toplam kalite kayıpları (Adet)"],
            ["Sağlam Ürün Miktarı", "=B14-B17", "Bir kerede doğru üretilen ürün miktarı"],
            ["", "", ""],
            ["KPI Göstergeleri", "Formüllü Sonuç", "KPI Formülü"],
            ["Kullanılabilirlik (Availability)", "=B9/B5", "Gerçek Çalışma / Net Yükleme"],
            ["Performans (Performance)", "=(B14*(B13/60))/B9", "(Üretim * Çevrim) / Çalışma Süresi"],
            ["Kalite (Quality)", "=B18/B14", "Sağlam Ürün / Toplam Üretim"],
            ["TOPLAM OEE", "=B21*B22*B23", "Kullanılabilirlik * Performans * Kalite"]
        ];

        this.renderPreview(dataMatrix);
        this.oeeData = dataMatrix;
    },

    drawOeeChart(shift, plan, breakdown, setup, speedLoss, qualityLoss, productive) {
        const canvas = document.getElementById('canvas-oee-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        
        const categories = [
            { name: 'Planlı', val: plan, color: '#64748b' },
            { name: 'Arıza', val: breakdown, color: '#ef4444' },
            { name: 'Ayar', val: setup, color: '#f59e0b' },
            { name: 'Hız', val: speedLoss, color: '#3b82f6' },
            { name: 'Kalite', val: qualityLoss, color: '#a855f7' },
            { name: 'OEE', val: Math.max(0, productive), color: '#10b981' }
        ];

        const totalVal = categories.reduce((sum, c) => sum + c.val, 0) || 1;
        const padding = 15;
        const barHeight = 25;
        const y = 30;
        const chartWidth = canvas.width - padding * 2;

        // Draw horizontal stacked bar
        let currentX = padding;
        categories.forEach(c => {
            if (c.val <= 0) return;
            const w = (c.val / totalVal) * chartWidth;
            ctx.fillStyle = c.color;
            ctx.fillRect(currentX, y, w, barHeight);
            currentX += w;
        });

        // Draw Legend (2 rows)
        ctx.fillStyle = textColor;
        ctx.font = '9px sans-serif';
        ctx.textAlign = 'left';
        
        categories.forEach((c, idx) => {
            const row = idx < 3 ? 0 : 1;
            const col = idx % 3;
            const xLoc = padding + col * (chartWidth / 3);
            const yLoc = y + barHeight + 25 + row * 18;

            ctx.fillStyle = c.color;
            ctx.fillRect(xLoc, yLoc - 7, 8, 8);
            
            ctx.fillStyle = textColor;
            const pct = ((c.val / totalVal) * 100).toFixed(1);
            ctx.fillText(`${c.name}: ${pct}%`, xLoc + 12, yLoc);
        });

        // Chart Title
        ctx.fillStyle = textColor;
        ctx.font = 'bold 10px sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText(`Toplam Süre Dağılımı (${shift.toFixed(0)} Dk)`, canvas.width / 2, 18);
    },

    calculateEoq() {
        const d = parseFloat(document.getElementById('eoq-d').value) || 0;
        const s = parseFloat(document.getElementById('eoq-s').value) || 0;
        const h = parseFloat(document.getElementById('eoq-h').value) || 0;

        let eoq = 0;
        let ordersPerYear = 0;

        if (h > 0) {
            eoq = Math.sqrt((2 * d * s) / h);
            ordersPerYear = eoq > 0 ? (d / eoq) : 0;
        }

        const qEl = document.getElementById('val-eoq-q');
        if (qEl) qEl.textContent = `${Math.round(eoq)} Adet`;
        const nEl = document.getElementById('val-eoq-n');
        if (nEl) nEl.textContent = `${ordersPerYear.toFixed(1)} Sipariş/Yıl`;

        // Draw curves on Canvas
        this.drawEoqChart(d, s, h, eoq);

        const dataMatrix = [
            ["Ekonomik Sipariş Miktarı (EOQ) Tablosu", "", ""],
            ["Parametre", "Değer", "Açıklama"],
            ["Yıllık Talep Miktarı (D)", d, "Yıllık toplam gereksinim (adet)"],
            ["Sipariş Verme Maliyeti (S)", s, "Sipariş başına hazırlık/satınalma maliyeti (TL)"],
            ["Yıllık Elde Tutma Maliyeti (H)", h, "Adet başına yıllık depo elde tutma maliyeti (TL)"],
            ["", "", ""],
            ["Hesaplama Sonuçları", "Formüllü Sonuç", "Formül Açıklaması"],
            ["Ekonomik Sipariş Miktarı (Q*)", "=SQRT(2*B3*B4/B5)", "Maliyeti minimize eden optimum sipariş boyutu"],
            ["Yıllık Sipariş Sayısı (N)", "=B3/B8", "Yıllık Talep / Q*"],
            ["Ortalama Stok Seviyesi", "=B8/2", "Q* / 2 (Adet)"],
            ["Yıllık Toplam Hazırlık Maliyeti", "=(B3/B8)*B4", "N * S"],
            ["Yıllık Toplam Elde Tutma Maliyeti", "=(B8/2)*B5", "(Q*/2) * H"],
            ["Toplam Değişken Maliyet", "=B11+B12", "Stok Yönetimi Toplam Ek Maliyeti"]
        ];

        this.renderPreview(dataMatrix);
        this.eoqData = dataMatrix;
    },

    drawEoqChart(d, s, h, eoq) {
        const canvas = document.getElementById('canvas-eoq-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        if (eoq <= 0) return;

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255,255,255,0.05)' : 'rgba(0,0,0,0.05)';

        const padding = { top: 15, right: 15, bottom: 25, left: 35 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        // Generate coordinates
        const qPoints = [];
        const orderCosts = [];
        const holdCosts = [];
        const totalCosts = [];

        const startQ = Math.round(eoq * 0.3);
        const endQ = Math.round(eoq * 1.8);
        const step = (endQ - startQ) / 30;

        for (let i = 0; i <= 30; i++) {
            const q = startQ + i * step;
            if (q <= 0) continue;
            const oCost = (d / q) * s;
            const hCost = (q / 2) * h;
            qPoints.push(q);
            orderCosts.push(oCost);
            holdCosts.push(hCost);
            totalCosts.push(oCost + hCost);
        }

        const maxCost = Math.max(...totalCosts) * 0.9;
        const minCost = 0;

        const getX = (q) => padding.left + ((q - startQ) / (endQ - startQ)) * width;
        const getY = (c) => padding.top + height - ((c - minCost) / (maxCost - minCost)) * height;

        // Draw axes and grids
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(padding.left, padding.top);
        ctx.lineTo(padding.left, padding.top + height);
        ctx.lineTo(padding.left + width, padding.top + height);
        ctx.stroke();

        // X and Y Labels
        ctx.fillStyle = textColor;
        ctx.font = '8px sans-serif';
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';
        ctx.fillText('Maliyet', padding.left - 5, padding.top + 5);
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        ctx.fillText('Sipariş Miktarı (Q)', padding.left + width / 2, padding.top + height + 6);

        // Draw Curves
        const drawCurve = (xArr, yArr, color, widthSize = 1.5) => {
            ctx.strokeStyle = color;
            ctx.lineWidth = widthSize;
            ctx.beginPath();
            xArr.forEach((q, idx) => {
                const x = getX(q);
                const y = getY(yArr[idx]);
                if (idx === 0) ctx.moveTo(x, y);
                else if (y >= padding.top && y <= padding.top + height) ctx.lineTo(x, y);
            });
            ctx.stroke();
        };

        drawCurve(qPoints, orderCosts, '#ef4444'); // Order cost (red)
        drawCurve(qPoints, holdCosts, '#3b82f6');  // Hold cost (blue)
        drawCurve(qPoints, totalCosts, '#10b981', 2.5); // Total cost (green)

        // Draw Vertical Line at EOQ
        const eoqX = getX(eoq);
        ctx.strokeStyle = '#f59e0b';
        ctx.lineWidth = 1;
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        ctx.moveTo(eoqX, padding.top);
        ctx.lineTo(eoqX, padding.top + height);
        ctx.stroke();
        ctx.setLineDash([]);

        // Label for EOQ
        ctx.fillStyle = '#f59e0b';
        ctx.font = 'bold 8px sans-serif';
        ctx.fillText(`Q* = ${Math.round(eoq)}`, eoqX, padding.top + height - 20);
    },

    calculateForecast() {
        const p1 = parseFloat(document.getElementById('fc-p1').value) || 0;
        const p2 = parseFloat(document.getElementById('fc-p2').value) || 0;
        const p3 = parseFloat(document.getElementById('fc-p3').value) || 0;
        const p4 = parseFloat(document.getElementById('fc-p4').value) || 0;
        const method = document.getElementById('fc-method').value;
        const n = parseInt(document.getElementById('fc-n').value) || 3;
        const alpha = parseFloat(document.getElementById('fc-alpha').value) || 0.3;

        const periods = [p1, p2, p3, p4];
        let forecastVal = 0;
        let descText = '';
        let formulaStr = '';
        let labelTitle = '5. Dönem Tahmini (F5)';

        if (method === 'sma') {
            let sum = 0;
            for (let i = 4 - n; i < 4; i++) {
                sum += periods[i];
            }
            forecastVal = sum / n;
            descText = `Son ${n} dönemin (${periods.slice(4 - n).join(', ')}) ortalaması.`;
            
            let startRow = 7 - n;
            formulaStr = `=AVERAGE(B${startRow}:B6)`;
            labelTitle = `5. Dönem Hareketli Ortalama (SMA)`;
        } else if (method === 'es') {
            // Exponential smoothing
            // F1 = P1
            // F2 = F1 = P1
            // F3 = a * P2 + (1-a)*F2
            // F4 = a * P3 + (1-a)*F3
            // F5 = a * P4 + (1-a)*F4
            let f = [p1, p1];
            for (let i = 2; i < 4; i++) {
                f.push(alpha * periods[i-1] + (1 - alpha) * f[i-1]);
            }
            forecastVal = alpha * periods[3] + (1 - alpha) * f[3];
            descText = `α = ${alpha} katsayısı ile Üssel Düzeltme tahmini.`;
            formulaStr = `=${alpha}*B6+(1-${alpha})*C6`;
            labelTitle = `5. Dönem Üssel Düzeltme (ES)`;
        } else if (method === 'lr') {
            // Linear regression y = ax + b
            // x = [1, 2, 3, 4]
            // meanX = 2.5
            const meanY = (p1 + p2 + p3 + p4) / 4;
            const cov = (1 - 2.5)*(p1 - meanY) + (2 - 2.5)*(p2 - meanY) + (3 - 2.5)*(p3 - meanY) + (4 - 2.5)*(p4 - meanY);
            const varX = Math.pow(1 - 2.5, 2) + Math.pow(2 - 2.5, 2) + Math.pow(3 - 2.5, 2) + Math.pow(4 - 2.5, 2);
            const b = cov / varX;
            const a = meanY - b * 2.5;
            forecastVal = a + b * 5;
            descText = `Doğrusal Regresyon Eğrisi: y = ${b.toFixed(2)}x + ${a.toFixed(2)}`;
            formulaStr = `=TREND(B3:B6,A3:A6,5)`;
            labelTitle = `5. Dönem Doğrusal Regresyon (LR)`;
        }

        const titleEl = document.getElementById('val-fc-title');
        if (titleEl) titleEl.textContent = labelTitle;
        const resEl = document.getElementById('val-fc-res');
        if (resEl) resEl.textContent = `${forecastVal.toFixed(1)} Birim`;
        const descEl = document.getElementById('val-fc-desc');
        if (descEl) descEl.textContent = descText;

        // Draw line chart on Canvas
        this.drawForecastChart(periods, forecastVal);

        let dataMatrix = [];
        if (method === 'sma') {
            let startRow = 7 - n;
            dataMatrix = [
                ["Basit Hareketli Ortalama Tahmin Şablonu", "", ""],
                ["Dönem", "Talep Miktarı", "Açıklama"],
                [1, p1, "Geçmiş talep verisi"],
                [2, p2, "Geçmiş talep verisi"],
                [3, p3, "Geçmiş talep verisi"],
                [4, p4, "Geçmiş talep verisi"],
                ["", "", ""],
                ["Tahmin Sonuçları", "Değer", "Excel Formülü"],
                ["Seçilen Dönem Sayısı (N)", n, "Geriye dönük baz alınan periyot sayısı"],
                ["5. Dönem Tahmini", `=AVERAGE(B${startRow}:B6)`, `B${startRow}:B6 aralığının ortalaması`]
            ];
        } else if (method === 'es') {
            dataMatrix = [
                ["Üssel Düzeltme (Exp Smoothing) Tahmin Şablonu", "", ""],
                ["Dönem", "Talep Miktarı", "Tahmini Değer (F)"],
                [1, p1, p1],
                [2, p2, "=C3"],
                [3, p3, `=${alpha}*B4+(1-${alpha})*C4`],
                [4, p4, `=${alpha}*B5+(1-${alpha})*C5`],
                [5, "", `=${alpha}*B6+(1-${alpha})*C6`],
                ["", "", ""],
                ["Parametreler", "", ""],
                ["Alfa Katsayısı (α)", alpha, "0.1 ile 1.0 arası ağırlık katsayısı"]
            ];
        } else if (method === 'lr') {
            dataMatrix = [
                ["Doğrusal Regresyon Tahmin Şablonu", "", ""],
                ["Dönem (x)", "Talep Miktarı (y)", "Açıklama"],
                [1, p1, "Geçmiş talep verisi"],
                [2, p2, "Geçmiş talep verisi"],
                [3, p3, "Geçmiş talep verisi"],
                [4, p4, "Geçmiş talep verisi"],
                [5, "=TREND(B3:B6,A3:A6,5)", "Eğilim projeksiyon tahmini"],
                ["", "", ""],
                ["Regresyon Parametresi", "Hesaplama Sonucu", "Açıklama"],
                ["Eğim Katsayısı (b)", "=SLOPE(B3:B6,A3:A6)", "Trend eğimi"],
                ["Kesişim Katsayısı (a)", "=INTERCEPT(B3:B6,A3:A6)", "Sabit terim"]
            ];
        }

        this.renderPreview(dataMatrix);
        this.fcData = dataMatrix;
    },

    drawForecastChart(demands, nextVal) {
        const canvas = document.getElementById('canvas-fc-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255,255,255,0.05)' : 'rgba(0,0,0,0.05)';

        const padding = { top: 15, right: 30, bottom: 25, left: 35 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        const points = [...demands, nextVal];
        const minVal = Math.min(...points) * 0.9;
        const maxVal = Math.max(...points) * 1.1;
        const range = maxVal - minVal;

        const getX = (idx) => padding.left + (idx / 4) * width;
        const getY = (val) => padding.top + height - ((val - minVal) / range) * height;

        // Draw grids
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(padding.left, padding.top);
        ctx.lineTo(padding.left, padding.top + height);
        ctx.lineTo(padding.left + width, padding.top + height);
        ctx.stroke();

        // Draw Past demand line
        ctx.strokeStyle = '#3b82f6';
        ctx.lineWidth = 2;
        ctx.beginPath();
        demands.forEach((d, idx) => {
            const x = getX(idx);
            const y = getY(d);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();

        // Draw dots
        ctx.fillStyle = '#3b82f6';
        demands.forEach((d, idx) => {
            ctx.beginPath();
            ctx.arc(getX(idx), getY(d), 3.5, 0, 2 * Math.PI);
            ctx.fill();
        });

        // Draw Projection Line to nextVal
        ctx.strokeStyle = '#ef4444';
        ctx.lineWidth = 2;
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        ctx.moveTo(getX(3), getY(demands[3]));
        ctx.lineTo(getX(4), getY(nextVal));
        ctx.stroke();
        ctx.setLineDash([]);

        // Projection dot
        ctx.fillStyle = '#ef4444';
        ctx.beginPath();
        ctx.arc(getX(4), getY(nextVal), 4.5, 0, 2 * Math.PI);
        ctx.fill();

        // Texts
        ctx.fillStyle = textColor;
        ctx.font = '8px sans-serif';
        ctx.textAlign = 'center';
        for (let i = 0; i <= 4; i++) {
            ctx.fillText(`${i + 1}. Dönem`, getX(i), padding.top + height + 10);
        }

        ctx.fillText(`Tahmin: ${nextVal.toFixed(1)}`, getX(4), getY(nextVal) - 8);
    },

    calculatePert() {
        const getVals = (task) => {
            const o = parseFloat(document.getElementById(`pert-o-${task}`).value) || 0;
            const m = parseFloat(document.getElementById(`pert-m-${task}`).value) || 0;
            const p = parseFloat(document.getElementById(`pert-p-${task}`).value) || 0;
            return {
                o, m, p,
                te: (o + 4 * m + p) / 6,
                var: Math.pow((p - o) / 6, 2)
            };
        };

        const tA = getVals('a');
        const tB = getVals('b');
        const tC = getVals('c');
        const tD = getVals('d');

        // Forward Pass:
        // A starts at 0
        const esA = 0;
        const efA = tA.te;

        // B starts when A finishes
        const esB = efA;
        const efB = esB + tB.te;

        // C starts when A finishes
        const esC = efA;
        const efC = esC + tC.te;

        // D starts when B and C finish
        const esD = Math.max(efB, efC);
        const efD = esD + tD.te;

        // Project total duration:
        const projectTe = efD;

        // Backward Pass:
        const lfD = projectTe;
        const lsD = lfD - tD.te;

        const lfB = lsD;
        const lsB = lfB - tB.te;

        const lfC = lsD;
        const lsC = lfC - tC.te;

        const lfA = Math.min(lsB, lsC);
        const lsA = lfA - tA.te;

        // Slacks
        const slackA = lsA - esA;
        const slackB = lsB - esB;
        const slackC = lsC - esC;
        const slackD = lsD - esD;

        // Critical Path
        const isCriticalB = slackB < 0.01;
        const isCriticalC = slackC < 0.01;
        const pathStr = isCriticalC ? 'A → C → D' : 'A → B → D';
        
        // Critical Variance
        const totalVar = tA.var + (isCriticalC ? tC.var : tB.var) + tD.var;

        const teEl = document.getElementById('val-pert-te');
        if (teEl) teEl.textContent = `${projectTe.toFixed(1)} Gün`;
        const varEl = document.getElementById('val-pert-var');
        if (varEl) varEl.textContent = totalVar.toFixed(2);
        const pathEl = document.getElementById('val-pert-path');
        if (pathEl) pathEl.textContent = `Kritik Yol: ${pathStr}`;

        // Draw Gantt Chart on Canvas
        const tasksList = [
            { name: 'A', es: esA, ef: efA, crit: true },
            { name: 'B', es: esB, ef: efB, crit: isCriticalB },
            { name: 'C', es: esC, ef: efC, crit: isCriticalC },
            { name: 'D', es: esD, ef: efD, crit: true }
        ];
        this.drawPertChart(tasksList, projectTe);

        const dataMatrix = [
            ["PERT Proje İş Süresi Analiz Raporu", "", "", "", "", ""],
            ["Görev", "İyimser (o)", "En Olası (m)", "Kötümser (p)", "Beklenen Süre (te)", "Varyans (σ²)"],
            ["A (Tasarım)", tA.o, tA.m, tA.p, "=(B3+4*C3+D3)/6", "=((D3-B3)/6)^2"],
            ["B (Tedarik)", tB.o, tB.m, tB.p, "=(B4+4*C4+D4)/6", "=((D4-B4)/6)^2"],
            ["C (Üretim)", tC.o, tC.m, tC.p, "=(B5+4*C5+D5)/6", "=((D5-B5)/6)^2"],
            ["D (Montaj)", tD.o, tD.m, tD.p, "=(B6+4*C6+D6)/6", "=((D6-B6)/6)^2"],
            ["", "", "", "", "", ""],
            ["CPM Proje Çıktıları", "Sonuç", "Açıklama", "", "", ""],
            ["Proje Beklenen Süresi", parseFloat(projectTe.toFixed(1)), `Kritik Yol Boyunca Beklenen Süre (${pathStr})`, "", "", ""],
            ["Kritik Yol Varyansı (σ²)", parseFloat(totalVar.toFixed(2)), "Kritik yoldaki işlerin süre varyansları toplamı", "", "", ""]
        ];

        this.renderPreview(dataMatrix);
        this.pertData = dataMatrix;
    },

    drawPertChart(tasks, totalTime) {
        const canvas = document.getElementById('canvas-pert-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255,255,255,0.05)' : 'rgba(0,0,0,0.05)';

        const padding = { top: 20, right: 20, bottom: 20, left: 55 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        const maxTime = totalTime || 1;
        const getX = (t) => padding.left + (t / maxTime) * width;
        
        // Draw timeline ticks
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.beginPath();
        for (let i = 0; i <= 5; i++) {
            const t = (maxTime * i) / 5;
            const x = getX(t);
            ctx.moveTo(x, padding.top);
            ctx.lineTo(x, padding.top + height);
            
            ctx.fillStyle = textColor;
            ctx.font = '8px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(`${t.toFixed(0)}G`, x, padding.top + height + 8);
        }
        ctx.stroke();

        // Draw Gantt bars
        const barHeight = 14;
        const gap = 10;
        
        tasks.forEach((t, idx) => {
            const y = padding.top + idx * (barHeight + gap) + 5;
            const startX = getX(t.es);
            const endX = getX(t.ef);
            const barW = Math.max(5, endX - startX);

            ctx.fillStyle = t.crit ? '#ef4444' : '#3b82f6';
            ctx.fillRect(startX, y, barW, barHeight);

            // Draw text label
            ctx.fillStyle = textColor;
            ctx.font = 'bold 9px sans-serif';
            ctx.textAlign = 'right';
            ctx.textBaseline = 'middle';
            ctx.fillText(t.name, padding.left - 8, y + barHeight / 2);
        });
    },

    calculateQueue() {
        const lambda = parseFloat(document.getElementById('q-lambda').value) || 0;
        const mu = parseFloat(document.getElementById('q-mu').value) || 0;
        const c = parseInt(document.getElementById('q-servers').value) || 1;
        const errEl = document.getElementById('q-error');

        let rho = 0;
        let l = 0;
        let w = 0;
        let lq = 0;

        const rhoEl = document.getElementById('val-q-rho');
        const lEl = document.getElementById('val-q-l');
        const wEl = document.getElementById('val-q-w');

        // Multi-server capacity stability condition: lambda < c * mu
        if (lambda >= c * mu) {
            if (errEl) errEl.classList.remove('hidden');
            if (rhoEl) rhoEl.textContent = "Kararsız";
            if (lEl) lEl.textContent = "Sonsuz";
            if (wEl) wEl.textContent = "Sonsuz";
            
            // Draw empty / unstable queue chart
            this.drawQueueChart(c, 0, true);
        } else {
            if (errEl) errEl.classList.add('hidden');
            
            rho = lambda / (c * mu);
            const r = lambda / mu; // traffic load

            // Factorial helper
            const fact = (n) => {
                if (n <= 1) return 1;
                let res = 1;
                for (let i = 2; i <= n; i++) res *= i;
                return res;
            };

            // Calculate P0
            let sum = 0;
            for (let nVal = 0; nVal < c; nVal++) {
                sum += Math.pow(r, nVal) / fact(nVal);
            }
            const p0 = 1 / (sum + Math.pow(r, c) / (fact(c) * (1 - rho)));

            // Calculate Lq
            lq = (p0 * Math.pow(r, c) * rho) / (fact(c) * Math.pow(1 - rho, 2));

            // Calculate L
            l = lq + r;

            // Calculate W (hours)
            w = l / lambda;

            if (rhoEl) rhoEl.textContent = `${Math.round(rho * 100)}%`;
            if (lEl) lEl.textContent = `${l.toFixed(2)} Birim`;
            if (wEl) wEl.textContent = `${Math.round(w * 60)} Dakika`;

            // Draw busy server indicators on Canvas
            this.drawQueueChart(c, rho, false);
        }

        const dataMatrix = [
            ["M/M/c Çoklu Sunucu Kuyruk Modeli", "", ""],
            ["Parametre", "Değer", "Açıklama"],
            ["Geliş Oranı (λ)", lambda, "Birim zamanda kuyruğa giren parça/müşteri sayısı"],
            ["Servis Oranı (μ)", mu, "Birim zamanda istasyonun maksimum servis kapasitesi"],
            ["Sunucu Sayısı (c)", c, "Sistemdeki paralel çalışan sunucu/makine sayısı"],
            ["", "", ""],
            ["Performans Ölçütleri", "Formüllü Sonuç", "Açıklama"],
            ["Sistem Doluluk Oranı (ρ)", "=B3/(B5*B4)", "Kapasite kullanım oranı (λ / c.μ)"],
            ["Kuyrukta Bekleyen Parça (Lq)", lq ? parseFloat(lq.toFixed(3)) : 0, "İşlem sırası bekleyen ortalama parça sayısı"],
            ["Sistemdeki Toplam Parça (L)", "=B9+(B3/B4)", "Kuyrukta bekleyen ve işlemde olan toplam parça sayısı"],
            ["Ortalama Toplam Zaman (W)", "=B10/B3", "Sistemde harcanan toplam süre (saat)"],
            ["Kuyrukta Bekleme Süresi (Wq)", "=B9/B3", "Sadece kuyrukta geçen bekleme süresi (saat)"]
        ];

        this.renderPreview(dataMatrix);
        this.queueData = dataMatrix;
    },

    drawQueueChart(c, rho, unstable) {
        const canvas = document.getElementById('canvas-queue-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';

        const centerY = canvas.height / 2;
        const serverX = canvas.width - 60;

        // Draw servers
        ctx.font = '8px sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';

        for (let i = 0; i < c; i++) {
            const offset = (c - 1) * 12;
            const y = centerY - offset + i * 24;

            // Determine if server is busy based on random simulation relative to rho
            const isBusy = !unstable && (Math.random() < rho);

            ctx.fillStyle = unstable ? '#ef4444' : (isBusy ? '#ef4444' : '#10b981');
            ctx.beginPath();
            ctx.arc(serverX, y, 9, 0, 2 * Math.PI);
            ctx.fill();

            // S label
            ctx.fillStyle = '#ffffff';
            ctx.fillText(`S${i+1}`, serverX, y);
        }

        // Draw queue lines
        if (unstable) {
            ctx.fillStyle = '#ef4444';
            ctx.font = 'bold 10px sans-serif';
            ctx.fillText('KUYRUK SONSUZA UZANIYOR (KARARSIZ)', serverX - 120, centerY);
        } else {
            ctx.fillStyle = textColor;
            ctx.font = '10px sans-serif';
            ctx.textAlign = 'right';
            ctx.fillText('Giriş Kuyruğu:', serverX - 80, centerY);

            // Draw queue circles
            ctx.fillStyle = '#3b82f6';
            const numQueueDots = Math.min(6, Math.round(rho * 10));
            for (let i = 0; i < numQueueDots; i++) {
                const x = serverX - 80 + i * 12;
                ctx.beginPath();
                ctx.arc(x, centerY, 4, 0, 2 * Math.PI);
                ctx.fill();
            }
        }
    },

    calculateTimeStudy() {
        const obs = [];
        for (let i = 1; i <= 8; i++) {
            const el = document.getElementById(`ts-o${i}`);
            const val = el ? parseFloat(el.value) : 0;
            if (!isNaN(val) && val > 0) {
                obs.push(val);
            }
        }
        
        const rating = (parseFloat(document.getElementById('ts-rating').value) || 100) / 100;
        const allowance = (parseFloat(document.getElementById('ts-allowance').value) || 0) / 100;
        const z = parseFloat(document.getElementById('ts-confidence').value) || 1.96;
        const accuracy = (parseFloat(document.getElementById('ts-accuracy').value) || 5) / 100;

        let mean = 0;
        let stdev = 0;
        let reqSize = 0;
        let normalTime = 0;
        let standardTime = 0;

        if (obs.length > 0) {
            const sum = obs.reduce((a, b) => a + b, 0);
            mean = sum / obs.length;

            if (obs.length > 1) {
                const variance = obs.reduce((sumSq, val) => sumSq + Math.pow(val - mean, 2), 0) / (obs.length - 1);
                stdev = Math.sqrt(variance);
            }

            normalTime = mean * rating;
            standardTime = normalTime * (1 + allowance);

            if (mean > 0 && stdev > 0) {
                reqSize = Math.pow((z * stdev) / (accuracy * mean), 2);
            }
        }

        const meanEl = document.getElementById('val-ts-mean');
        const stdevEl = document.getElementById('val-ts-stdev');
        const reqEl = document.getElementById('val-ts-reqsize');
        const stdEl = document.getElementById('val-ts-stdtime');

        if (meanEl) meanEl.textContent = mean.toFixed(2);
        if (stdevEl) stdevEl.textContent = stdev.toFixed(3);
        if (reqEl) reqEl.textContent = String(Math.ceil(reqSize));
        if (stdEl) stdEl.textContent = standardTime.toFixed(2);

        this.drawTimeStudyChart(obs, standardTime);

        // Preview matrix
        const dataMatrix = [
            ["Zaman Etüdü Raporu & Standart Zaman Hesabı", "", ""],
            ["Parametre / Gözlem", "Değer", "Açıklama"],
        ];
        
        obs.forEach((val, idx) => {
            dataMatrix.push([`Gözlem ${idx + 1}`, val, "Ölçülen çevrim süresi"]);
        });

        // Add Excel formula-based calculations
        const meanRow = 3 + obs.length;
        const stdevRow = meanRow + 1;
        const ratingRow = stdevRow + 1;
        const normalRow = ratingRow + 1;
        const allowanceRow = normalRow + 1;
        const standardRow = allowanceRow + 1;

        dataMatrix.push(["Ortalama Gözlenen Süre", `=AVERAGE(B3:B${2 + obs.length})`, "Gözlemlerin aritmetik ortalaması"]);
        dataMatrix.push(["Örneklem Standart Sapması (s)", `=STDEV.S(B3:B${2 + obs.length})`, "Ölçüm verilerinin standart sapması"]);
        dataMatrix.push(["Tempo Katsayısı (Rating)", rating, "İşçinin tempo performansı oranı"]);
        dataMatrix.push(["Normal Süre (NT)", `=B${meanRow}*B${ratingRow}`, "Ortalama Süre * Tempo"]);
        dataMatrix.push(["Tolerans Oranı (Allowances)", allowance, "Kişisel, yorgunluk ve gecikme toleransları"]);
        dataMatrix.push(["STANDART ZAMAN (ST)", `=B${normalRow}*(1+B${allowanceRow})`, "Normal Süre * (1 + Tolerans)"]);

        this.renderPreview(dataMatrix);
        this.timestudyData = dataMatrix;
    },

    drawTimeStudyChart(obs, standardTime) {
        const canvas = document.getElementById('canvas-ts-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255,255,255,0.06)' : 'rgba(0,0,0,0.06)';

        const padding = { top: 20, right: 20, bottom: 25, left: 40 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        if (obs.length === 0) return;

        const maxVal = Math.max(...obs, standardTime || 10) * 1.2;
        const minVal = 0;

        const getY = (val) => padding.top + height * (1 - (val - minVal) / (maxVal - minVal));
        const getX = (idx) => padding.left + (width / (obs.length - 1 || 1)) * idx;

        // Draw horizontal grid lines
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        for (let i = 0; i <= 4; i++) {
            const val = minVal + (maxVal - minVal) * (i / 4);
            const y = getY(val);
            ctx.beginPath();
            ctx.moveTo(padding.left, y);
            ctx.lineTo(canvas.width - padding.right, y);
            ctx.stroke();

            // Draw Y-axis labels
            ctx.fillStyle = textColor;
            ctx.font = '8px sans-serif';
            ctx.textAlign = 'right';
            ctx.fillText(val.toFixed(1), padding.left - 5, y + 3);
        }

        // Draw X-axis labels
        ctx.textAlign = 'center';
        obs.forEach((_, idx) => {
            const x = getX(idx);
            ctx.fillText(`G${idx+1}`, x, padding.top + height + 12);
        });

        // Draw observations line and dots
        ctx.strokeStyle = '#3b82f6';
        ctx.lineWidth = 2;
        ctx.beginPath();
        obs.forEach((val, idx) => {
            const x = getX(idx);
            const y = getY(val);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();

        obs.forEach((val, idx) => {
            const x = getX(idx);
            const y = getY(val);
            ctx.fillStyle = '#ffffff';
            ctx.strokeStyle = '#3b82f6';
            ctx.lineWidth = 2;
            ctx.beginPath();
            ctx.arc(x, y, 4, 0, 2 * Math.PI);
            ctx.fill();
            ctx.stroke();
        });

        // Draw Standard Time horizontal line
        if (standardTime > 0) {
            const stdY = getY(standardTime);
            ctx.strokeStyle = '#ef4444';
            ctx.lineWidth = 1.5;
            ctx.setLineDash([5, 4]);
            ctx.beginPath();
            ctx.moveTo(padding.left, stdY);
            ctx.lineTo(canvas.width - padding.right, stdY);
            ctx.stroke();
            ctx.setLineDash([]); // Reset line dash

            // Draw label for standard time
            ctx.fillStyle = '#ef4444';
            ctx.font = 'bold 8px sans-serif';
            ctx.textAlign = 'left';
            ctx.fillText(`ST = ${standardTime.toFixed(2)}`, padding.left + 5, stdY - 5);
        }
    },

    calculateScheduling() {
        const jobs = [
            { name: 'A', p1: parseFloat(document.getElementById('sch-p1-a').value) || 0, p2: parseFloat(document.getElementById('sch-p2-a').value) || 0, d: parseFloat(document.getElementById('sch-d-a').value) || 0 },
            { name: 'B', p1: parseFloat(document.getElementById('sch-p1-b').value) || 0, p2: parseFloat(document.getElementById('sch-p2-b').value) || 0, d: parseFloat(document.getElementById('sch-d-b').value) || 0 },
            { name: 'C', p1: parseFloat(document.getElementById('sch-p1-c').value) || 0, p2: parseFloat(document.getElementById('sch-p2-c').value) || 0, d: parseFloat(document.getElementById('sch-d-c').value) || 0 },
            { name: 'D', p1: parseFloat(document.getElementById('sch-p1-d').value) || 0, p2: parseFloat(document.getElementById('sch-p2-d').value) || 0, d: parseFloat(document.getElementById('sch-d-d').value) || 0 }
        ];

        const rule = document.getElementById('sch-rule').value;
        let sequence = [];

        if (rule === 'spt') {
            sequence = [...jobs].sort((x, y) => x.p1 - y.p1);
        } else if (rule === 'lpt') {
            sequence = [...jobs].sort((x, y) => y.p1 - x.p1);
        } else if (rule === 'edd') {
            sequence = [...jobs].sort((x, y) => x.d - y.d);
        } else if (rule === 'johnson') {
            let remainingJobs = [...jobs];
            let leftIndex = 0;
            let rightIndex = jobs.length - 1;
            let resultSeq = new Array(jobs.length);

            while (remainingJobs.length > 0) {
                let minTime = Infinity;
                let minJobIdx = -1;
                let minMachine = 1;

                remainingJobs.forEach((job, idx) => {
                    if (job.p1 < minTime) {
                        minTime = job.p1;
                        minJobIdx = idx;
                        minMachine = 1;
                    }
                    if (job.p2 < minTime) {
                        minTime = job.p2;
                        minJobIdx = idx;
                        minMachine = 2;
                    }
                });

                const selectedJob = remainingJobs[minJobIdx];
                remainingJobs.splice(minJobIdx, 1);

                if (minMachine === 1) {
                    resultSeq[leftIndex] = selectedJob;
                    leftIndex++;
                } else {
                    resultSeq[rightIndex] = selectedJob;
                    rightIndex--;
                }
            }
            sequence = resultSeq;
        }

        // Calculate Gantt parameters and metrics
        let timeline = [];
        let makespan = 0;
        let totalFlow = 0;
        let totalTardiness = 0;
        let tardyJobsCount = 0;

        let m1End = 0;
        let m2End = 0;

        sequence.forEach(job => {
            const m1Start = m1End;
            m1End = m1Start + job.p1;

            let m2Start = 0;
            let currentJobEnd = m1End;

            if (rule === 'johnson') {
                m2Start = Math.max(m2End, m1End);
                m2End = m2Start + job.p2;
                currentJobEnd = m2End;
            }

            const tardiness = Math.max(0, currentJobEnd - job.d);
            if (tardiness > 0) tardyJobsCount++;
            totalTardiness += tardiness;
            totalFlow += currentJobEnd;

            timeline.push({
                name: job.name,
                m1Start,
                m1End,
                m2Start,
                m2End,
                d: job.d,
                tardiness
            });
        });

        makespan = rule === 'johnson' ? m2End : m1End;
        const avgFlow = totalFlow / jobs.length;
        const avgTardiness = totalTardiness / jobs.length;

        const orderText = sequence.map(j => j.name).join(' → ');

        const orderEl = document.getElementById('val-sch-order');
        const makespanEl = document.getElementById('val-sch-makespan');
        const flowEl = document.getElementById('val-sch-flow');
        const tardinessEl = document.getElementById('val-sch-tardiness');

        if (orderEl) orderEl.textContent = orderText;
        if (makespanEl) makespanEl.textContent = `${makespan.toFixed(1)} Gün`;
        if (flowEl) flowEl.textContent = `${avgFlow.toFixed(1)} Gün`;
        if (tardinessEl) tardinessEl.textContent = `${tardyJobsCount} İş / ${avgTardiness.toFixed(1)} Gün`;

        this.drawSchedulingChart(timeline, rule === 'johnson');

        // Excel Matrix preview
        const dataMatrix = [
            ["İş Çizelgeleme ve Sıralama Raporu", "", ""],
            ["Görev Sırası", "Değer / Formül", "Açıklama"],
        ];

        sequence.forEach((job, idx) => {
            dataMatrix.push([`${idx + 1}. Sıradaki İş`, job.name, `İşlem Süresi M1: ${job.p1} ${rule === 'johnson' ? ', M2: ' + job.p2 : ''}`]);
        });

        dataMatrix.push(["Toplam Tamamlanma Süresi (Makespan)", makespan, "Son işin makineden çıkış zamanı"]);
        dataMatrix.push(["Ortalama Akış Süresi", avgFlow, "İşlerin sistemde tamamlanma sürelerinin ortalaması"]);
        dataMatrix.push(["Geciken İş Sayısı", tardyJobsCount, "Teslim süresini aşan toplam iş adedi"]);
        dataMatrix.push(["Ortalama Gecikme Süresi", avgTardiness, "İşlerin teslim sürelerine göre ortalama gecikmesi"]);

        this.renderPreview(dataMatrix);
        this.schedulingData = dataMatrix;
    },

    drawSchedulingChart(timeline, hasM2) {
        const canvas = document.getElementById('canvas-sch-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, canvas.width, canvas.height);

        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255,255,255,0.06)' : 'rgba(0,0,0,0.06)';

        const padding = { top: 25, right: 30, bottom: 25, left: 60 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;

        if (timeline.length === 0) return;

        const maxTime = Math.max(...timeline.map(t => hasM2 ? t.m2End : t.m1End), 10);
        const getX = (time) => padding.left + (time / maxTime) * width;

        // Draw grid ticks
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.beginPath();
        for (let i = 0; i <= 5; i++) {
            const t = (maxTime * i) / 5;
            const x = getX(t);
            ctx.moveTo(x, padding.top);
            ctx.lineTo(x, padding.top + height);

            ctx.fillStyle = textColor;
            ctx.font = '8px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(`${t.toFixed(0)}G`, x, padding.top + height + 10);
        }
        ctx.stroke();

        // Draw Machine rows
        ctx.fillStyle = textColor;
        ctx.font = 'bold 9px sans-serif';
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';

        ctx.fillText('Makine 1', padding.left - 10, padding.top + (hasM2 ? height / 4 : height / 2));
        if (hasM2) {
            ctx.fillText('Makine 2', padding.left - 10, padding.top + (height * 3) / 4);
        }

        const jobColors = {
            'A': '#ef4444',
            'B': '#3b82f6',
            'C': '#10b981',
            'D': '#f59e0b'
        };

        const barHeight = hasM2 ? height / 3 : height / 2;

        timeline.forEach(t => {
            const color = jobColors[t.name] || '#64748b';

            // Draw Machine 1 bar
            const x1Start = getX(t.m1Start);
            const x1End = getX(t.m1End);
            const y1 = padding.top + (hasM2 ? height / 4 : height / 2) - barHeight / 2;

            ctx.fillStyle = color;
            ctx.fillRect(x1Start, y1, Math.max(2, x1End - x1Start), barHeight);

            // Job Text M1
            ctx.fillStyle = '#ffffff';
            ctx.font = 'bold 9px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(t.name, x1Start + (x1End - x1Start) / 2, y1 + barHeight / 2);

            // Draw Machine 2 bar (if Johnson)
            if (hasM2) {
                const x2Start = getX(t.m2Start);
                const x2End = getX(t.m2End);
                const y2 = padding.top + (height * 3) / 4 - barHeight / 2;

                ctx.fillStyle = color;
                ctx.fillRect(x2Start, y2, Math.max(2, x2End - x2Start), barHeight);

                // Job Text M2
                ctx.fillStyle = '#ffffff';
                ctx.fillText(t.name, x2Start + (x2End - x2Start) / 2, y2 + barHeight / 2);
            }
        });
    },

    getExcelColName(colIdx) {
        let name = '';
        let num = colIdx;
        while (num >= 0) {
            name = String.fromCharCode((num % 26) + 65) + name;
            num = Math.floor(num / 26) - 1;
        }
        return name;
    },

    renderPreview(matrix) {
        const table = document.getElementById('excel-preview-table-el');
        if (!table || !matrix || matrix.length === 0) return;
        table.innerHTML = '';

        const maxCols = matrix.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0);
        let headerTr = document.createElement('tr');
        let headerHtml = '<td class="col-idx"></td>';
        for (let c = 0; c < maxCols; c++) {
            headerHtml += `<td>${this.getExcelColName(c)}</td>`;
        }
        headerTr.innerHTML = headerHtml;
        table.appendChild(headerTr);

        matrix.forEach((row, idx) => {
            const tr = document.createElement('tr');
            const rowNum = idx + 1;
            let rowHtml = `<td class="col-idx">${rowNum}</td>`;

            for (let c = 0; c < maxCols; c++) {
                let cellVal = row && row[c] !== undefined ? row[c] : "";
                let displayed = cellVal;
                let cellClass = "";

                if (typeof cellVal === 'string' && cellVal.startsWith('=')) {
                    if (typeof I18n !== 'undefined' && I18n.translateFormula) {
                        displayed = I18n.translateFormula(cellVal, AppState.currentLang);
                    } else if (typeof translateFormula === 'function') {
                        displayed = translateFormula(cellVal, AppState.currentLang);
                    }
                    cellClass = ' class="excel-formula-val"';
                }
                rowHtml += `<td${cellClass}>${displayed}</td>`;
            }
            tr.innerHTML = rowHtml;
            table.appendChild(tr);
        });
    },

    copyToExcel() {
        let activeData = this.getActiveData();
        if (!activeData) return;

        let tsvContent = '';
        activeData.forEach(row => {
            const rowString = row.map(cell => {
                if (typeof cell === 'string' && cell.startsWith('=')) {
                    if (typeof I18n !== 'undefined' && I18n.translateFormula) {
                        return I18n.translateFormula(cell, AppState.currentLang);
                    } else if (typeof translateFormula === 'function') {
                        return translateFormula(cell, AppState.currentLang);
                    }
                }
                return cell;
            }).join('\t');
            tsvContent += rowString + '\n';
        });

        navigator.clipboard.writeText(tsvContent).then(() => {
            Toast.success("Tablo panoya kopyalandı! Excel'e gidip Ctrl + V yapabilirsiniz.");
        }).catch(err => {
            Toast.error("Kopyalama hatası: " + err);
        });
    },

    getActiveData() {
        if (AppState.activeCalc === 'oee') return this.oeeData;
        if (AppState.activeCalc === 'eoq') return this.eoqData;
        if (AppState.activeCalc === 'forecast') return this.fcData;
        if (AppState.activeCalc === 'pert') return this.pertData;
        if (AppState.activeCalc === 'queue') return this.queueData;
        if (AppState.activeCalc === 'timestudy') return this.timestudyData;
        if (AppState.activeCalc === 'scheduling') return this.schedulingData;
        return null;
    },

    async downloadAsXlsx() {
        if (!AppState.isDesktop) {
            Toast.error("Bu özellik sadece masaüstü uygulamasında aktiftir.");
            return;
        }

        let activeData = this.getActiveData();
        if (!activeData) return;

        const sheetNames = {
            'oee': 'OEE & 6 Büyük Kayıp',
            'eoq': 'EOQ & Duyarlılık',
            'forecast': 'Talep Tahminleme',
            'pert': 'PERT CPM Proje',
            'queue': 'MMc Kuyruk Modeli',
            'timestudy': 'Zaman Etüdü Analizi',
            'scheduling': 'İş Sıralama Çizelgesi'
        };

        const defName = `${AppState.activeCalc}_analizi.xlsx`;
        const filePath = await window.electronAPI.saveFile(defName);

        if (filePath) {
            Toast.success("Excel dosyası hazırlanıyor...");
            const result = await window.electronAPI.writeFile(filePath, sheetNames[AppState.activeCalc], activeData, AppState.currentLang);
            if (result.success) {
                Toast.success("Excel dosyası başarıyla kaydedildi!");
            } else {
                Toast.error("Dosya yazma hatası: " + result.error);
            }
        }
    }
};
