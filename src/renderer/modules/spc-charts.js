// IE-Excel Pro v2.0 — SPC Kontrol Grafikleri Modülü
const SpcCharts = {
    activeSpc: 'xbar-r', // 'xbar-r', 'p-chart', 'c-chart'
    data: [],

    init() {
        // Selector buttons for chart types
        const typeButtons = document.querySelectorAll('.spc-sel-btn');
        typeButtons.forEach(btn => {
            btn.addEventListener('click', (e) => {
                typeButtons.forEach(b => b.classList.remove('active'));
                btn.classList.add('active');
                
                const type = btn.getAttribute('data-spc');
                this.changeSpcType(type);
            });
        });

        // Other buttons
        const addRowBtn = document.getElementById('btn-spc-add-row');
        if (addRowBtn) {
            addRowBtn.addEventListener('click', () => this.addRow());
        }

        const analyzeBtn = document.getElementById('btn-spc-analyze');
        if (analyzeBtn) {
            analyzeBtn.addEventListener('click', () => this.analyze());
        }

        const sampleBtn = document.getElementById('btn-spc-sample');
        if (sampleBtn) {
            sampleBtn.addEventListener('click', () => this.loadSampleData());
        }

        const clearBtn = document.getElementById('btn-spc-clear');
        if (clearBtn) {
            clearBtn.addEventListener('click', () => this.clear());
        }

        const copyTsvBtn = document.getElementById('btn-spc-copy-tsv');
        if (copyTsvBtn) {
            copyTsvBtn.addEventListener('click', () => this.copyToTsv());
        }

        const downloadXlsxBtn = document.getElementById('btn-spc-download-xlsx');
        if (downloadXlsxBtn) {
            downloadXlsxBtn.addEventListener('click', () => this.downloadAsXlsx());
        }

        // Initialize with X-bar R
        this.changeSpcType('xbar-r');
    },

    changeSpcType(type) {
        this.activeSpc = type;

        const inputTitle = document.getElementById('spc-input-title');
        const addRowBtn = document.getElementById('btn-spc-add-row');
        const head = document.getElementById('spc-table-head');

        if (type === 'xbar-r') {
            if (inputTitle) inputTitle.textContent = 'X-bar R Ölçüm Girişi';
            if (addRowBtn) addRowBtn.textContent = '+ Yeni Örnek Grubu Ekle';
            if (head) {
                head.innerHTML = `
                    <tr>
                        <th style="width: 70px;">Grup No</th>
                        <th>Ölçüm 1 (X1)</th>
                        <th>Ölçüm 2 (X2)</th>
                        <th>Ölçüm 3 (X3)</th>
                        <th>Ölçüm 4 (X4)</th>
                        <th>Ölçüm 5 (X5)</th>
                        <th style="width: 50px;">Sil</th>
                    </tr>
                `;
            }
        } else if (type === 'p-chart') {
            if (inputTitle) inputTitle.textContent = 'P-Grafiği Niteliksel Veri Girişi';
            if (addRowBtn) addRowBtn.textContent = '+ Yeni Dönem/Grup Ekle';
            if (head) {
                head.innerHTML = `
                    <tr>
                        <th style="width: 80px;">Grup No</th>
                        <th>Toplam Örnek Hacmi (n)</th>
                        <th>Kusurlu Sayısı (d)</th>
                        <th style="width: 50px;">Sil</th>
                    </tr>
                `;
            }
        } else if (type === 'c-chart') {
            if (inputTitle) inputTitle.textContent = 'C-Grafiği Kusur Sayısı Girişi';
            if (addRowBtn) addRowBtn.textContent = '+ Yeni Birim Ekle';
            if (head) {
                head.innerHTML = `
                    <tr>
                        <th style="width: 80px;">Birim No</th>
                        <th>Tespit Edilen Kusur Sayısı (c)</th>
                        <th style="width: 50px;">Sil</th>
                    </tr>
                `;
            }
        }

        this.clear();
        this.loadSampleData();
    },

    addRow(vals = null) {
        const tbody = document.getElementById('spc-table-body');
        if (!tbody) return;

        const rowCount = tbody.children.length + 1;
        const tr = document.createElement('tr');

        if (this.activeSpc === 'xbar-r') {
            const v = vals || ['', '', '', '', ''];
            tr.innerHTML = `
                <td style="text-align: center; font-weight: bold;">${rowCount}</td>
                <td><input type="number" step="any" class="form-input spc-val" value="${v[0]}"></td>
                <td><input type="number" step="any" class="form-input spc-val" value="${v[1]}"></td>
                <td><input type="number" step="any" class="form-input spc-val" value="${v[2]}"></td>
                <td><input type="number" step="any" class="form-input spc-val" value="${v[3]}"></td>
                <td><input type="number" step="any" class="form-input spc-val" value="${v[4]}"></td>
                <td style="text-align: center;"><button class="btn-delete-row" title="Sil">×</button></td>
            `;
        } else if (this.activeSpc === 'p-chart') {
            const v = vals || ['', ''];
            tr.innerHTML = `
                <td style="text-align: center; font-weight: bold;">${rowCount}</td>
                <td><input type="number" class="form-input spc-n" value="${v[0]}" placeholder="Örn: 100"></td>
                <td><input type="number" class="form-input spc-d" value="${v[1]}" placeholder="Örn: 4"></td>
                <td style="text-align: center;"><button class="btn-delete-row" title="Sil">×</button></td>
            `;
        } else if (this.activeSpc === 'c-chart') {
            const v = vals || [''];
            tr.innerHTML = `
                <td style="text-align: center; font-weight: bold;">${rowCount}</td>
                <td><input type="number" class="form-input spc-c" value="${v[0]}" placeholder="Örn: 3"></td>
                <td style="text-align: center;"><button class="btn-delete-row" title="Sil">×</button></td>
            `;
        }

        tr.querySelector('.btn-delete-row').addEventListener('click', () => {
            tr.remove();
            this.reindexRows();
            if (tbody.children.length === 0) {
                this.addRow();
            }
        });

        tbody.appendChild(tr);
    },

    reindexRows() {
        const tbody = document.getElementById('spc-table-body');
        if (!tbody) return;
        Array.from(tbody.children).forEach((tr, idx) => {
            tr.firstElementChild.textContent = idx + 1;
        });
    },

    clear() {
        const tbody = document.getElementById('spc-table-body');
        if (tbody) tbody.innerHTML = '';
        
        for (let i = 0; i < 5; i++) {
            this.addRow();
        }

        // Reset Alert
        const alertBox = document.getElementById('spc-alert-box');
        if (alertBox) {
            alertBox.className = 'alert-box green-alert';
            alertBox.textContent = 'Proses kararlı. Kontrol dışı veya Western Electric kurallarını ihlal eden nokta bulunmadı.';
        }

        // Clear Canvas
        const canvas = document.getElementById('canvas-spc-chart');
        if (canvas) {
            const ctx = canvas.getContext('2d');
            ctx.clearRect(0, 0, canvas.width, canvas.height);
        }

        // Clear Preview Table
        const previewTable = document.getElementById('excel-preview-table-spc');
        if (previewTable) previewTable.innerHTML = '';

        this.data = [];
    },

    loadSampleData() {
        const tbody = document.getElementById('spc-table-body');
        if (tbody) tbody.innerHTML = '';

        if (this.activeSpc === 'xbar-r') {
            const samples = [
                [10.2, 9.9, 10.1, 10.0, 9.8],
                [10.1, 10.3, 10.0, 10.2, 9.9],
                [9.8, 9.7, 10.0, 10.1, 9.9],
                [10.4, 10.2, 10.1, 10.3, 10.0],
                [9.9, 10.0, 10.1, 9.8, 10.2],
                [10.0, 10.1, 9.9, 10.0, 10.0],
                [10.6, 10.7, 10.5, 10.8, 10.6], // Out of control high mean
                [10.1, 10.0, 9.9, 10.2, 9.8],
                [9.9, 9.8, 10.0, 9.7, 10.1],
                [10.2, 10.3, 10.1, 10.0, 10.4]
            ];
            samples.forEach(s => this.addRow(s));
        } else if (this.activeSpc === 'p-chart') {
            const samples = [
                [100, 4],
                [100, 2],
                [100, 5],
                [100, 3],
                [100, 14], // Out of control high defect rate
                [100, 2],
                [100, 4],
                [100, 3]
            ];
            samples.forEach(s => this.addRow(s));
        } else if (this.activeSpc === 'c-chart') {
            const samples = [
                [3], [1], [4], [2], [11], // Out of control high defect count
                [2], [3], [1], [0], [2]
            ];
            samples.forEach(s => this.addRow(s));
        }

        this.analyze();
    },

    analyze() {
        const trs = document.querySelectorAll('#spc-table-body tr');
        const groups = [];

        trs.forEach((tr, idx) => {
            const groupNum = idx + 1;

            if (this.activeSpc === 'xbar-r') {
                const inputs = tr.querySelectorAll('.spc-val');
                const vals = Array.from(inputs).map(inp => parseFloat(inp.value));
                if (vals.every(v => !isNaN(v))) {
                    groups.push({ groupNum, vals });
                }
            } else if (this.activeSpc === 'p-chart') {
                const n = parseInt(tr.querySelector('.spc-n').value);
                const d = parseInt(tr.querySelector('.spc-d').value);
                if (!isNaN(n) && !isNaN(d) && n > 0 && d >= 0) {
                    groups.push({ groupNum, n, d });
                }
            } else if (this.activeSpc === 'c-chart') {
                const c = parseInt(tr.querySelector('.spc-c').value);
                if (!isNaN(c) && c >= 0) {
                    groups.push({ groupNum, c });
                }
            }
        });

        if (groups.length === 0) {
            Toast.error('Lütfen analiz için geçerli ve eksiksiz veriler girin.');
            return;
        }

        let chartPoints = [];
        let uclList = [];
        let clList = [];
        let lclList = [];
        let violations = [];

        if (this.activeSpc === 'xbar-r') {
            // Subgroup size n = 5
            const n = 5;
            const A2 = 0.577; // Constant for n = 5

            // Calculate means and ranges for each subgroup
            const subgroupMeans = [];
            const subgroupRanges = [];

            groups.forEach(g => {
                const sum = g.vals.reduce((a, b) => a + b, 0);
                const mean = sum / n;
                const min = Math.min(...g.vals);
                const max = Math.max(...g.vals);
                const range = max - min;

                subgroupMeans.push(mean);
                subgroupRanges.push(range);
            });

            // Overall Mean (X-doublebar) and Average Range (R-bar)
            const xDoubleBar = subgroupMeans.reduce((a, b) => a + b, 0) / groups.length;
            const rBar = subgroupRanges.reduce((a, b) => a + b, 0) / groups.length;

            const ucl = xDoubleBar + A2 * rBar;
            const cl = xDoubleBar;
            const lcl = Math.max(0, xDoubleBar - A2 * rBar);

            groups.forEach((g, idx) => {
                const point = subgroupMeans[idx];
                chartPoints.push(point);
                uclList.push(ucl);
                clList.push(cl);
                lclList.push(lcl);

                if (point > ucl || point < lcl) {
                    violations.push({ groupNum: g.groupNum, value: point, limit: point > ucl ? 'UCL' : 'LCL' });
                }
            });

            this.data = groups.map((g, idx) => ({
                groupNum: g.groupNum,
                vals: g.vals,
                mean: subgroupMeans[idx],
                range: subgroupRanges[idx],
                ucl, cl, lcl
            }));

        } else if (this.activeSpc === 'p-chart') {
            // P Chart Calculations
            let totalSampled = 0;
            let totalDefectives = 0;

            groups.forEach(g => {
                totalSampled += g.n;
                totalDefectives += g.d;
            });

            const pBar = totalSampled > 0 ? (totalDefectives / totalSampled) : 0;

            groups.forEach(g => {
                const p = g.d / g.n;
                const stdDev = Math.sqrt((pBar * (1 - pBar)) / g.n);
                const ucl = pBar + 3 * stdDev;
                const cl = pBar;
                const lcl = Math.max(0, pBar - 3 * stdDev);

                chartPoints.push(p);
                uclList.push(ucl);
                clList.push(cl);
                lclList.push(lcl);

                if (p > ucl || p < lcl) {
                    violations.push({ groupNum: g.groupNum, value: p, limit: p > ucl ? 'UCL' : 'LCL' });
                }
            });

            this.data = groups.map((g, idx) => ({
                groupNum: g.groupNum,
                n: g.n,
                d: g.d,
                p: g.d / g.n,
                ucl: uclList[idx],
                cl: clList[idx],
                lcl: lclList[idx]
            }));

        } else if (this.activeSpc === 'c-chart') {
            // C Chart Calculations (Poisson count)
            const cSum = groups.reduce((sum, g) => sum + g.c, 0);
            const cBar = cSum / groups.length;

            const ucl = cBar + 3 * Math.sqrt(cBar);
            const cl = cBar;
            const lcl = Math.max(0, cBar - 3 * Math.sqrt(cBar));

            groups.forEach(g => {
                chartPoints.push(g.c);
                uclList.push(ucl);
                clList.push(cl);
                lclList.push(lcl);

                if (g.c > ucl || g.c < lcl) {
                    violations.push({ groupNum: g.groupNum, value: g.c, limit: g.c > ucl ? 'UCL' : 'LCL' });
                }
            });

            this.data = groups.map(g => ({
                groupNum: g.groupNum,
                c: g.c,
                ucl, cl, lcl
            }));
        }

        // Detect Western Electric Rule 2: 9 points in a row on the same side of CL
        let consecutiveSideCount = 0;
        let side = 0; // 1 for above CL, -1 for below CL
        let weRule2Violations = [];

        chartPoints.forEach((p, idx) => {
            const cl = clList[idx];
            const currentSide = p > cl ? 1 : (p < cl ? -1 : 0);
            if (currentSide === 0) {
                consecutiveSideCount = 0;
                side = 0;
            } else if (currentSide === side) {
                consecutiveSideCount++;
                if (consecutiveSideCount >= 9) {
                    weRule2Violations.push(groups[idx].groupNum);
                }
            } else {
                consecutiveSideCount = 1;
                side = currentSide;
            }
        });

        // Update process status alert box
        const alertBox = document.getElementById('spc-alert-box');
        if (alertBox) {
            if (violations.length > 0 || weRule2Violations.length > 0) {
                alertBox.className = 'alert-box red-alert';
                let alertMsg = '⚠️ <strong>UYARI: Proses Kontrol Dışı!</strong><br>';
                
                if (violations.length > 0) {
                    alertMsg += 'Limit Dışı Noktalar:<br>';
                    violations.forEach(v => {
                        const valDisp = this.activeSpc === 'p-chart' ? `${(v.value * 100).toFixed(1)}%` : v.value.toFixed(2);
                        alertMsg += `- Örnek Grup ${v.groupNum}: Değer ${valDisp} (${v.limit} sınırını aştı)<br>`;
                    });
                }
                
                if (weRule2Violations.length > 0) {
                    alertMsg += '<br>Western Electric İhlalleri:<br>';
                    alertMsg += `- Örnek Grup [${weRule2Violations.join(', ')}]: Merkez çizgisinin aynı tarafında ardışık 9 veya daha fazla nokta tespit edildi. (Trend sapması!)`;
                }

                alertBox.innerHTML = alertMsg;
            } else {
                alertBox.className = 'alert-box green-alert';
                alertBox.innerHTML = '✅ <strong>Proses Kararlı.</strong> Kontrol dışı veya Western Electric kurallarını ihlal eden nokta bulunmadı.';
            }
        }

        // Draw SPC Chart on Canvas
        this.drawChart(chartPoints, uclList, clList, lclList, violations.map(v => v.groupNum));

        // Render Excel Preview Table
        this.renderPreviewTable();
    },

    drawChart(points, ucls, cls, lcls, violationGroupNums) {
        const canvas = document.getElementById('canvas-spc-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255, 255, 255, 0.05)' : 'rgba(0, 0, 0, 0.05)';
        
        const padding = { top: 25, right: 55, bottom: 40, left: 45 };
        const width = canvas.width - padding.left - padding.right;
        const height = canvas.height - padding.top - padding.bottom;
        
        const n = points.length;
        if (n === 0) return;

        // Calculate Y limits based on all points and control limits
        const allY = [...points, ...ucls, ...lcls];
        const minY = Math.min(...allY) * 0.95;
        const maxY = Math.max(...allY) * 1.05;
        const rangeY = maxY - minY || 1;

        // Draw axes and grid lines
        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.fillStyle = textColor;
        ctx.font = '10px sans-serif';

        ctx.beginPath();
        ctx.moveTo(padding.left, padding.top);
        ctx.lineTo(padding.left, padding.top + height);
        ctx.lineTo(padding.left + width, padding.top + height);
        ctx.stroke();

        // Y Axis Labels
        ctx.textAlign = 'right';
        ctx.textBaseline = 'middle';
        for (let i = 0; i <= 4; i++) {
            const yVal = minY + (rangeY * i / 4);
            const y = padding.top + height - (height * i / 4);
            
            let yValDisp = yVal.toFixed(2);
            if (this.activeSpc === 'p-chart') {
                yValDisp = `${(yVal * 100).toFixed(1)}%`;
            }
            ctx.fillText(yValDisp, padding.left - 8, y);

            if (i > 0 && i < 4) {
                ctx.beginPath();
                ctx.moveTo(padding.left, y);
                ctx.lineTo(padding.left + width, y);
                ctx.stroke();
            }
        }

        // X Axis labels (Group Numbers)
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        const stepX = width / (n - 1 || 1);
        for (let i = 0; i < n; i++) {
            const x = padding.left + i * stepX;
            ctx.fillText(i + 1, x, padding.top + height + 6);
        }

        // Draw LCL, CL, UCL lines (dashed or colored)
        const getCanvasY = (val) => padding.top + height - ((val - minY) / rangeY) * height;

        // LCL Line (Red dashed or straight)
        ctx.lineWidth = 1.5;
        ctx.strokeStyle = '#ef4444'; // Red for UCL/LCL
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        points.forEach((p, idx) => {
            const x = padding.left + idx * stepX;
            const y = getCanvasY(lcls[idx]);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();

        // UCL Line
        ctx.beginPath();
        points.forEach((p, idx) => {
            const x = padding.left + idx * stepX;
            const y = getCanvasY(ucls[idx]);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();
        ctx.setLineDash([]); // Reset dash

        // Label for UCL and LCL on right side
        ctx.fillStyle = '#ef4444';
        ctx.font = 'bold 9px sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText('UCL', padding.left + width + 5, getCanvasY(ucls[n-1]));
        ctx.fillText('LCL', padding.left + width + 5, getCanvasY(lcls[n-1]));

        // CL Line (Green or Blue)
        ctx.strokeStyle = '#10b981'; // Green for CL
        ctx.lineWidth = 1.5;
        ctx.beginPath();
        points.forEach((p, idx) => {
            const x = padding.left + idx * stepX;
            const y = getCanvasY(cls[idx]);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();
        ctx.fillStyle = '#10b981';
        ctx.fillText('CL', padding.left + width + 5, getCanvasY(cls[n-1]));

        // Draw Process Data Line
        ctx.strokeStyle = isDark ? '#3b82f6' : '#2563eb'; // Blue
        ctx.lineWidth = 2;
        ctx.beginPath();
        points.forEach((p, idx) => {
            const x = padding.left + idx * stepX;
            const y = getCanvasY(p);
            if (idx === 0) ctx.moveTo(x, y);
            else ctx.lineTo(x, y);
        });
        ctx.stroke();

        // Draw dots (Red if out of control, blue otherwise)
        points.forEach((p, idx) => {
            const x = padding.left + idx * stepX;
            const y = getCanvasY(p);
            const isViolation = violationGroupNums.includes(idx + 1);

            ctx.fillStyle = isViolation ? '#ef4444' : '#3b82f6';
            ctx.beginPath();
            ctx.arc(x, y, isViolation ? 5 : 3.5, 0, 2 * Math.PI);
            ctx.fill();

            if (isViolation) {
                // Outer ring for violations
                ctx.strokeStyle = '#ffffff';
                ctx.lineWidth = 1.2;
                ctx.beginPath();
                ctx.arc(x, y, 7, 0, 2 * Math.PI);
                ctx.stroke();
            }
        });
    },

    renderPreviewTable() {
        const table = document.getElementById('excel-preview-table-spc');
        if (!table) return;
        table.innerHTML = '';

        if (this.data.length === 0) return;

        // Row 1: Title
        const titleTr = document.createElement('tr');
        let titleText = 'SPC Kontrol Raporu';
        let colCount = 5;

        if (this.activeSpc === 'xbar-r') {
            titleText = 'X-bar Proses Ortalama Kontrol Raporu';
            colCount = 11;
        } else if (this.activeSpc === 'p-chart') {
            titleText = 'P-Grafiği Kusurlu Oranı Kontrol Raporu';
            colCount = 7;
        } else if (this.activeSpc === 'c-chart') {
            titleText = 'C-Grafiği Kusur Sayısı Kontrol Raporu';
            colCount = 5;
        }

        titleTr.innerHTML = `<td class="col-idx">1</td><td colspan="${colCount}" style="background:#1e293b; color:#fff; font-weight:bold; font-size:1.1rem; padding:8px;">${titleText}</td>`;
        table.appendChild(titleTr);

        // Row 2: Headers
        const headerTr = document.createElement('tr');
        let headerHtml = '<td class="col-idx">2</td>';
        
        if (this.activeSpc === 'xbar-r') {
            headerHtml += `
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Grup No</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">X1</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">X2</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">X3</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">X4</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">X5</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Grup Ortalaması (X-bar)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Grup Genişliği (R)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">UCL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">CL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">LCL</td>
            `;
        } else if (this.activeSpc === 'p-chart') {
            headerHtml += `
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Grup No</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Örnek Hacmi (n)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Kusurlu Sayısı (d)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Kusurlu Oranı (p)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">UCL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">CL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">LCL</td>
            `;
        } else if (this.activeSpc === 'c-chart') {
            headerHtml += `
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Birim No</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">Hata Sayısı (c)</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">UCL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">CL</td>
                <td style="font-weight:bold; background:#f1f5f9; color:#1f2937;">LCL</td>
            `;
        }
        headerTr.innerHTML = headerHtml;
        table.appendChild(headerTr);

        // Row 3..N+2: Data Rows
        this.data.forEach((row, index) => {
            const tr = document.createElement('tr');
            const rowNum = index + 3;
            let rowHtml = `<td class="col-idx">${rowNum}</td><td style="font-weight:bold;">${row.groupNum}</td>`;

            if (this.activeSpc === 'xbar-r') {
                // X1..X5
                row.vals.forEach(v => {
                    rowHtml += `<td>${v}</td>`;
                });
                
                // Formulate Formulas
                const meanF = `=AVERAGE(B${rowNum}:F${rowNum})`;
                const rangeF = `=MAX(B${rowNum}:F${rowNum})-MIN(B${rowNum}:F${rowNum})`;
                
                // UCL, CL, LCL formulas using Excel averages
                const lastRow = this.data.length + 2;
                const clF = `=AVERAGE(G$3:G$${lastRow})`;
                const uclF = `=J${rowNum}+0.577*AVERAGE(H$3:H$${lastRow})`;
                const lclF = `=MAX(0, J${rowNum}-0.577*AVERAGE(H$3:H$${lastRow})`;

                rowHtml += `
                    <td class="excel-formula-val">${I18n.translateFormula(meanF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(rangeF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(uclF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(clF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(lclF, AppState.currentLang)}</td>
                `;
            } else if (this.activeSpc === 'p-chart') {
                const lastRow = this.data.length + 2;
                const pF = `=C${rowNum}/B${rowNum}`;
                const clF = `=SUM(C$3:C$${lastRow})/SUM(B$3:B$${lastRow})`;
                const uclF = `=F${rowNum}+3*SQRT(F${rowNum}*(1-F${rowNum})/B${rowNum})`;
                const lclF = `=MAX(0, F${rowNum}-3*SQRT(F${rowNum}*(1-F${rowNum})/B${rowNum})`;

                rowHtml += `
                    <td>${row.n}</td>
                    <td>${row.d}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(pF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(uclF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(clF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(lclF, AppState.currentLang)}</td>
                `;
            } else if (this.activeSpc === 'c-chart') {
                const lastRow = this.data.length + 2;
                const clF = `=AVERAGE(B$3:B$${lastRow})`;
                const uclF = `=D${rowNum}+3*SQRT(D${rowNum})`;
                const lclF = `=MAX(0, D${rowNum}-3*SQRT(D${rowNum})`;

                rowHtml += `
                    <td>${row.c}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(uclF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(clF, AppState.currentLang)}</td>
                    <td class="excel-formula-val">${I18n.translateFormula(lclF, AppState.currentLang)}</td>
                `;
            }

            tr.innerHTML = rowHtml;
            table.appendChild(tr);
        });
    },

    buildMatrix() {
        if (this.data.length === 0) return null;

        let matrix = [];
        const lastRow = this.data.length + 2;

        if (this.activeSpc === 'xbar-r') {
            matrix.push(
                ["X-bar & R Kontrol Grafiği Raporu", "", "", "", "", "", "", "", "", "", ""],
                ["Grup No", "X1", "X2", "X3", "X4", "X5", "Grup Ortalaması (X-bar)", "Grup Genişliği (R)", "UCL", "CL", "LCL"]
            );

            this.data.forEach((row, idx) => {
                const rowNum = idx + 3;
                const meanF = `=AVERAGE(B${rowNum}:F${rowNum})`;
                const rangeF = `=MAX(B${rowNum}:F${rowNum})-MIN(B${rowNum}:F${rowNum})`;
                const clF = `=AVERAGE(G$3:G$${lastRow})`;
                const uclF = `=J${rowNum}+0.577*AVERAGE(H$3:H$${lastRow})`;
                const lclF = `=J${rowNum}-0.577*AVERAGE(H$3:H$${lastRow})`;

                matrix.push([
                    row.groupNum,
                    ...row.vals,
                    meanF,
                    rangeF,
                    uclF,
                    clF,
                    lclF
                ]);
            });
        } else if (this.activeSpc === 'p-chart') {
            matrix.push(
                ["P-Grafiği Kusurlu Oranı Kontrol Raporu", "", "", "", "", "", ""],
                ["Grup No", "Örnek Hacmi (n)", "Kusurlu Sayısı (d)", "Kusurlu Oranı (p)", "UCL", "CL", "LCL"]
            );

            this.data.forEach((row, idx) => {
                const rowNum = idx + 3;
                const pF = `=C${rowNum}/B${rowNum}`;
                const clF = `=SUM(C$3:C$${lastRow})/SUM(B$3:B$${lastRow})`;
                const uclF = `=F${rowNum}+3*SQRT(F${rowNum}*(1-F${rowNum})/B${rowNum})`;
                const lclF = `=MAX(0, F${rowNum}-3*SQRT(F${rowNum}*(1-F${rowNum})/B${rowNum}))`;

                matrix.push([
                    row.groupNum,
                    row.n,
                    row.d,
                    pF,
                    uclF,
                    clF,
                    lclF
                ]);
            });
        } else if (this.activeSpc === 'c-chart') {
            matrix.push(
                ["C-Grafiği Kusur Sayısı Kontrol Raporu", "", "", "", ""],
                ["Birim No", "Hata Sayısı (c)", "UCL", "CL", "LCL"]
            );

            this.data.forEach((row, idx) => {
                const rowNum = idx + 3;
                const clF = `=AVERAGE(B$3:B$${lastRow})`;
                const uclF = `=D${rowNum}+3*SQRT(D${rowNum})`;
                const lclF = `=MAX(0, D${rowNum}-3*SQRT(D${rowNum}))`;

                matrix.push([
                    row.groupNum,
                    row.c,
                    uclF,
                    clF,
                    lclF
                ]);
            });
        }

        return matrix;
    },

    copyToTsv() {
        const matrix = this.buildMatrix();
        if (!matrix) return;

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
            Toast.success("SPC analiz verileri kopyalandı! Excel'de Ctrl + V yapabilirsiniz.");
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
        if (!matrix) return;

        const defName = `spc_${this.activeSpc}_analizi.xlsx`;
        const filePath = await window.electronAPI.saveFile(defName);

        if (filePath) {
            Toast.success("Excel dosyası hazırlanıyor...");
            const result = await window.electronAPI.writeFile(filePath, 'SPC Analizi', matrix, AppState.currentLang);
            if (result.success) {
                Toast.success("Excel dosyası başarıyla kaydedildi!");
            } else {
                Toast.error("Dosya kaydedilemedi: " + result.error);
            }
        }
    }
};
