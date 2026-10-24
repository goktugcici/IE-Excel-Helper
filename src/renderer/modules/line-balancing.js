// IE-Excel Pro v3.6 — Montaj Hattı Dengeleme Modülü (Assembly Line Balancing)
// Konumsal Ağırlık Yöntemi (RPW / Helgeson-Birnie), Öncelik Ağı ve İstasyon Doluluk Şeması

const LineBalancing = {
    // 1. Parametreler ve Durum
    cycleTime: 60, // Çevrim süresi (saniye)
    
    // Varsayılan görev seti: Otomotiv Koltuk Montaj Hattı
    tasks: [
        { id: 'A', name: 'Alt İskelet Konumlandırma', time: 25, preds: [] },
        { id: 'B', name: 'Yay ve Sünger Montajı', time: 30, preds: ['A'] },
        { id: 'C', name: 'Koltuk Isıtma Pedi Montajı', time: 18, preds: ['A'] },
        { id: 'D', name: 'Kumaş/Deri Giydirme', time: 42, preds: ['B'] },
        { id: 'E', name: 'Hava Yastığı (Airbag) Modülü', time: 22, preds: ['C'] },
        { id: 'F', name: 'Sırtlık Mekanizması Sabitleme', time: 35, preds: ['C'] },
        { id: 'G', name: 'Kablo Demeti ve Soket Bağlantısı', time: 20, preds: ['D', 'E'] },
        { id: 'H', name: 'Kızak ve Motor Birleştirme', time: 40, preds: ['F'] },
        { id: 'I', name: 'Fonksiyonel Test ve Son Kontrol', time: 28, preds: ['G', 'H'] }
    ],

    // Analiz Çıktıları
    results: {
        pwMap: {},           // Görev bazlı Positional Weight
        followersMap: {},    // Görev ardılları
        stations: [],        // [{ id: 1, tasks: ['A', 'C'], totalTime: 43, idleTime: 17 }]
        taskStationMap: {},  // { 'A': 1, 'C': 1, ... }
        totalTaskTime: 0,
        theoreticalMinStations: 0,
        actualStations: 0,
        lineEfficiency: 0,   // %
        balanceDelay: 0,     // %
        smoothnessIndex: 0,
        totalIdleTime: 0
    },

    // Renk Paleti (İstasyonlar için)
    stationColors: [
        '#3b82f6', '#10b981', '#f59e0b', '#8b5cf6', 
        '#ec4899', '#06b6d4', '#f97316', '#6366f1',
        '#14b8a6', '#e11d48'
    ],

    /**
     * Modülü başlat
     */
    init() {
        // Çevrim Süresi Girdisi
        const cycleInput = document.getElementById('alb-cycle-input');
        if (cycleInput) {
            cycleInput.value = this.cycleTime;
            cycleInput.addEventListener('input', (e) => {
                let val = parseFloat(e.target.value);
                if (val && val > 0) {
                    this.cycleTime = val;
                    this.calculate();
                }
            });
        }

        // Görev Ekleme Butonu
        const addBtn = document.getElementById('btn-alb-add-task');
        if (addBtn) {
            addBtn.addEventListener('click', () => this.addTaskFromInput());
        }

        // Enter ile ekleme
        const taskTimeInput = document.getElementById('alb-task-time');
        if (taskTimeInput) {
            taskTimeInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.addTaskFromInput();
            });
        }

        // Örnek Senaryo Presetleri
        const presetSelect = document.getElementById('alb-preset-select');
        if (presetSelect) {
            presetSelect.addEventListener('change', (e) => this.loadPreset(e.target.value));
        }

        // Excel Dışa Aktarma Butonu
        const exportBtn = document.getElementById('btn-alb-export-excel');
        if (exportBtn) {
            exportBtn.addEventListener('click', () => this.exportToExcel());
        }

        // İlk hesaplama ve render
        this.calculate();
    },

    /**
     * Örnek Şablon Yükle
     */
    loadPreset(presetName) {
        if (presetName === 'automotive') {
            this.cycleTime = 60;
            this.tasks = [
                { id: 'A', name: 'Alt İskelet Konumlandırma', time: 25, preds: [] },
                { id: 'B', name: 'Yay ve Sünger Montajı', time: 30, preds: ['A'] },
                { id: 'C', name: 'Koltuk Isıtma Pedi Montajı', time: 18, preds: ['A'] },
                { id: 'D', name: 'Kumaş/Deri Giydirme', time: 42, preds: ['B'] },
                { id: 'E', name: 'Hava Yastığı (Airbag) Modülü', time: 22, preds: ['C'] },
                { id: 'F', name: 'Sırtlık Mekanizması Sabitleme', time: 35, preds: ['C'] },
                { id: 'G', name: 'Kablo Demeti ve Soket Bağlantısı', time: 20, preds: ['D', 'E'] },
                { id: 'H', name: 'Kızak ve Motor Birleştirme', time: 40, preds: ['F'] },
                { id: 'I', name: 'Fonksiyonel Test ve Son Kontrol', time: 28, preds: ['G', 'H'] }
            ];
        } else if (presetName === 'appliance') {
            this.cycleTime = 50;
            this.tasks = [
                { id: 'A', name: 'Gövde Sacı Bükme', time: 20, preds: [] },
                { id: 'B', name: 'Motor ve Pompa Yerleşimi', time: 35, preds: ['A'] },
                { id: 'C', name: 'Su Giriş Valfi Montajı', time: 15, preds: ['A'] },
                { id: 'D', name: 'Kazan Askı Yayları Bağlama', time: 25, preds: ['B'] },
                { id: 'E', name: 'Elektronik Kart (PCB) Sabitleme', time: 20, preds: ['C'] },
                { id: 'F', name: 'Hortum ve Kelepçe Bağlantıları', time: 30, preds: ['D', 'E'] },
                { id: 'G', name: 'Ön Panel ve Düğme Montajı', time: 18, preds: ['E'] },
                { id: 'H', name: 'Elektrik Güvenlik Testi', time: 22, preds: ['F', 'G'] }
            ];
        } else if (presetName === 'electronics') {
            this.cycleTime = 40;
            this.tasks = [
                { id: 'A', name: 'PCB Şasiye Montaj', time: 12, preds: [] },
                { id: 'B', name: 'Güç Kaynağı Entegrasyonu', time: 18, preds: ['A'] },
                { id: 'C', name: 'Soğutucu Blok ve Fan', time: 25, preds: ['A'] },
                { id: 'D', name: 'Kablo Gruplaması', time: 15, preds: ['B', 'C'] },
                { id: 'E', name: 'Dış Kasa Kapatma', time: 16, preds: ['D'] },
                { id: 'F', name: 'Yazılım Yükleme & Test', time: 30, preds: ['E'] }
            ];
        }

        const cycleInput = document.getElementById('alb-cycle-input');
        if (cycleInput) cycleInput.value = this.cycleTime;

        this.calculate();
    },

    /**
     * Arayüzden Yeni Görev Ekle
     */
    addTaskFromInput() {
        const idInput = document.getElementById('alb-task-id');
        const nameInput = document.getElementById('alb-task-name');
        const timeInput = document.getElementById('alb-task-time');
        const predsInput = document.getElementById('alb-task-preds');

        if (!idInput || !timeInput) return;

        let id = idInput.value.trim().toUpperCase();
        let name = nameInput ? nameInput.value.trim() : '';
        let time = parseFloat(timeInput.value);
        let predsRaw = predsInput ? predsInput.value.trim() : '';

        if (!id) {
            Toast.error(AppState.currentLang === 'TR' ? 'Lütfen bir görev kodu girin (örn: J)' : 'Please enter a task code (e.g. J)');
            return;
        }

        if (isNaN(time) || time <= 0) {
            Toast.error(AppState.currentLang === 'TR' ? 'Lütfen geçerli bir görev süresi girin.' : 'Please enter a valid task time.');
            return;
        }

        // Görev ID çakışma kontrolü
        if (this.tasks.some(t => t.id === id)) {
            Toast.error(AppState.currentLang === 'TR' ? `Görev ${id} zaten mevcut!` : `Task ${id} already exists!`);
            return;
        }

        // Öncül görevleri parse et
        let preds = [];
        if (predsRaw) {
            preds = predsRaw.split(/[,;\s]+/).map(p => p.trim().toUpperCase()).filter(p => p.length > 0 && p !== '-');
        }

        // Öncüllerin mevcut olup olmadığını kontrol et
        const existingIds = new Set(this.tasks.map(t => t.id));
        for (let p of preds) {
            if (!existingIds.has(p)) {
                Toast.error(AppState.currentLang === 'TR' ? `Tanımlanmamış öncül görev: ${p}` : `Undefined predecessor: ${p}`);
                return;
            }
        }

        this.tasks.push({
            id: id,
            name: name || `Görev ${id}`,
            time: time,
            preds: preds
        });

        // Formu sıfırla
        idInput.value = '';
        if (nameInput) nameInput.value = '';
        timeInput.value = '';
        if (predsInput) predsInput.value = '';

        this.calculate();
        Toast.success(AppState.currentLang === 'TR' ? `Görev ${id} başarıyla eklendi.` : `Task ${id} added successfully.`);
    },

    /**
     * Görev Sil
     */
    removeTask(taskId) {
        // Bu göreve bağımlı olan görev var mı kontrolü
        const dependents = this.tasks.filter(t => t.preds.includes(taskId));
        if (dependents.length > 0) {
            const depNames = dependents.map(d => d.id).join(', ');
            Toast.error(AppState.currentLang === 'TR' 
                ? `Bu görev silinemez! Şu görevler buna bağımlıdır: ${depNames}`
                : `Cannot delete task! The following tasks depend on it: ${depNames}`);
            return;
        }

        this.tasks = this.tasks.filter(t => t.id !== taskId);
        this.calculate();
        Toast.info(AppState.currentLang === 'TR' ? `Görev ${taskId} silindi.` : `Task ${taskId} removed.`);
    },

    /**
     * Ana Hesaplama Motoru (RPW Algoritması)
     */
    calculate() {
        if (!this.tasks || this.tasks.length === 0) {
            this.renderEmpty();
            return;
        }

        const taskMap = {};
        this.tasks.forEach(t => { taskMap[t.id] = t; });

        // 1. Her görevin doğrudan ve dolaylı tüm ardıllarını (followers) bul
        const followersMap = {};
        this.tasks.forEach(t => { followersMap[t.id] = new Set(); });

        // Doğrudan ardılları oluştur
        this.tasks.forEach(t => {
            t.preds.forEach(predId => {
                if (followersMap[predId]) {
                    followersMap[predId].add(t.id);
                }
            });
        });

        // Dolaylı ardılları yay (Transitive Closure / DFS)
        const getAllFollowers = (taskId, visited = new Set()) => {
            let all = new Set(followersMap[taskId] || []);
            all.forEach(follower => {
                if (!visited.has(follower)) {
                    visited.add(follower);
                    const sub = getAllFollowers(follower, visited);
                    sub.forEach(s => all.add(s));
                }
            });
            return all;
        };

        const fullFollowersMap = {};
        this.tasks.forEach(t => {
            fullFollowersMap[t.id] = getAllFollowers(t.id);
        });

        // 2. Konumsal Ağırlık (Ranked Positional Weight - PW) Hesabı
        // PW_i = time_i + sum(time of all followers)
        const pwMap = {};
        let totalTaskTime = 0;

        this.tasks.forEach(t => {
            let pw = t.time;
            fullFollowersMap[t.id].forEach(fId => {
                if (taskMap[fId]) {
                    pw += taskMap[fId].time;
                }
            });
            pwMap[t.id] = pw;
            totalTaskTime += t.time;
        });

        // 3. Görevleri Positional Weight'e göre azalan sırada sırala
        const sortedTasks = [...this.tasks].sort((a, b) => {
            return (pwMap[b.id] || 0) - (pwMap[a.id] || 0);
        });

        // 4. İstasyonlara Atama Algoritması
        const assignedTasks = new Set();
        const taskStationMap = {};
        const stations = [];
        let currentStationIdx = 1;
        let currentStationTasks = [];
        let currentStationTime = 0;

        // Çevrim süresini aşan tekil görev var mı uyarısı
        const maxSingleTime = Math.max(...this.tasks.map(t => t.time));
        if (maxSingleTime > this.cycleTime) {
            Toast.warning(AppState.currentLang === 'TR'
                ? `Dikkat: En uzun görev süresi (${maxSingleTime}s), çevrim süresini (${this.cycleTime}s) aşıyor! Çevrim süresini artırın.`
                : `Warning: Longest task (${maxSingleTime}s) exceeds cycle time (${this.cycleTime}s)!`);
        }

        while (assignedTasks.size < this.tasks.length) {
            let taskAssignedInThisPass = false;

            for (let task of sortedTasks) {
                if (assignedTasks.has(task.id)) continue;

                // Öncülleri tamamlandı mı?
                const allPredsAssigned = task.preds.every(p => assignedTasks.has(p));

                if (allPredsAssigned) {
                    // Mevcut istasyona sığıyor mu?
                    if (currentStationTime + task.time <= this.cycleTime) {
                        currentStationTasks.push(task);
                        currentStationTime += task.time;
                        assignedTasks.add(task.id);
                        taskStationMap[task.id] = currentStationIdx;
                        taskAssignedInThisPass = true;
                    }
                }
            }

            // Eğer bu turda mevcut istasyona başka görev atanamadıysa istasyonu kapat ve yenisine geç
            if (!taskAssignedInThisPass) {
                if (currentStationTasks.length > 0) {
                    stations.push({
                        id: currentStationIdx,
                        tasks: currentStationTasks,
                        totalTime: currentStationTime,
                        idleTime: Math.max(0, this.cycleTime - currentStationTime)
                    });
                    currentStationIdx++;
                    currentStationTasks = [];
                    currentStationTime = 0;
                } else {
                    // Hiçbir görev sığmıyorsa (örn. görev süresi > çevrim süresi) tek başına zorunlu aç
                    const remainingTask = sortedTasks.find(t => !assignedTasks.has(t.id) && t.preds.every(p => assignedTasks.has(p)));
                    if (remainingTask) {
                        stations.push({
                            id: currentStationIdx,
                            tasks: [remainingTask],
                            totalTime: remainingTask.time,
                            idleTime: Math.max(0, this.cycleTime - remainingTask.time)
                        });
                        assignedTasks.add(remainingTask.id);
                        taskStationMap[remainingTask.id] = currentStationIdx;
                        currentStationIdx++;
                    } else {
                        break; // Döngüsel öncül ilişkisi kilitlenmesi önleme
                    }
                }
            }
        }

        // Son kalan istasyon varsa ekle
        if (currentStationTasks.length > 0) {
            stations.push({
                id: currentStationIdx,
                tasks: currentStationTasks,
                totalTime: currentStationTime,
                idleTime: Math.max(0, this.cycleTime - currentStationTime)
            });
        }

        // 5. KPI Metrikleri
        const actualStations = stations.length;
        const theoreticalMinStations = Math.ceil(totalTaskTime / this.cycleTime);
        const totalCapacity = actualStations * this.cycleTime;
        const lineEfficiency = totalCapacity > 0 ? (totalTaskTime / totalCapacity) * 100 : 0;
        const balanceDelay = 100 - lineEfficiency;
        const totalIdleTime = Math.max(0, totalCapacity - totalTaskTime);

        // Yumuşaklık İndeksi: SI = sqrt(sum((C - Tj)^2))
        let varianceSum = 0;
        stations.forEach(st => {
            varianceSum += Math.pow(this.cycleTime - st.totalTime, 2);
        });
        const smoothnessIndex = Math.sqrt(varianceSum);

        // Sonuçları sakla
        this.results = {
            pwMap,
            followersMap: fullFollowersMap,
            stations,
            taskStationMap,
            totalTaskTime,
            theoreticalMinStations,
            actualStations,
            lineEfficiency,
            balanceDelay,
            smoothnessIndex,
            totalIdleTime
        };

        // UI Güncelle
        this.renderResults();
        this.renderTable();
        this.renderWorkloadChart();
        this.renderPrecedenceChart();
    },

    /**
     * KPI Kartlarını Ekrana Bas
     */
    renderResults() {
        const r = this.results;

        const elMinK = document.getElementById('alb-kpi-min-stations');
        if (elMinK) elMinK.textContent = r.theoreticalMinStations;

        const elActualK = document.getElementById('alb-kpi-actual-stations');
        if (elActualK) elActualK.textContent = r.actualStations;

        const elEfficiency = document.getElementById('alb-kpi-efficiency');
        if (elEfficiency) {
            elEfficiency.textContent = `%${r.lineEfficiency.toFixed(1)}`;
            elEfficiency.style.color = r.lineEfficiency >= 85 ? '#10b981' : (r.lineEfficiency >= 70 ? '#f59e0b' : '#ef4444');
        }

        const elDelay = document.getElementById('alb-kpi-delay');
        if (elDelay) elDelay.textContent = `%${r.balanceDelay.toFixed(1)}`;

        const elIdle = document.getElementById('alb-kpi-idle');
        if (elIdle) elIdle.textContent = `${r.totalIdleTime.toFixed(1)} sn`;

        const elSmoothness = document.getElementById('alb-kpi-smoothness');
        if (elSmoothness) elSmoothness.textContent = r.smoothnessIndex.toFixed(2);
    },

    /**
     * Görevler Tablosunu Çiz
     */
    renderTable() {
        const tbody = document.getElementById('alb-tasks-tbody');
        if (!tbody) return;

        tbody.innerHTML = '';
        const lang = AppState.currentLang;

        this.tasks.forEach((t, index) => {
            const pw = this.results.pwMap[t.id] || t.time;
            const stationNum = this.results.taskStationMap[t.id] || '-';
            const stationColor = stationNum !== '-' ? this.stationColors[(stationNum - 1) % this.stationColors.length] : '#94a3b8';

            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td style="font-weight: 700; color: #fff;">${t.id}</td>
                <td>${t.name}</td>
                <td style="font-family: var(--font-mono); font-weight: 600;">${t.time} sn</td>
                <td>${t.preds.length > 0 ? t.preds.map(p => `<span class="badge" style="background: rgba(255,255,255,0.08);">${p}</span>`).join(' ') : '<span style="color: var(--text-muted);">-</span>'}</td>
                <td style="font-family: var(--font-mono); color: var(--accent-cyan);">${pw}</td>
                <td>
                    <span class="badge" style="background: ${stationColor}22; color: ${stationColor}; border: 1px solid ${stationColor}55; font-weight: 700;">
                        ${lang === 'TR' ? `İstasyon ${stationNum}` : `Station ${stationNum}`}
                    </span>
                </td>
                <td style="text-align: right;">
                    <button class="btn btn-icon btn-sm btn-delete-task" data-id="${t.id}" title="${lang === 'TR' ? 'Görevi Sil' : 'Delete Task'}" style="background: transparent; color: #ef4444; border: none; padding: 4px;">
                        <svg viewBox="0 0 24 24" width="16" height="16"><path fill="currentColor" d="M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z"/></svg>
                    </button>
                </td>
            `;

            tbody.appendChild(tr);
        });

        // Silme butonlarını bağla
        tbody.querySelectorAll('.btn-delete-task').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const id = btn.getAttribute('data-id');
                this.removeTask(id);
            });
        });
    },

    /**
     * Grafik 1: İstasyon Doluluk Dağılımı (Bar Chart)
     */
    renderWorkloadChart() {
        const canvas = document.getElementById('alb-workload-canvas');
        if (!canvas) return;

        const ctx = canvas.getContext('2d');
        const width = canvas.width;
        const height = canvas.height;

        ctx.clearRect(0, 0, width, height);

        const stations = this.results.stations;
        if (!stations || stations.length === 0) return;

        const padding = { top: 40, right: 30, bottom: 50, left: 60 };
        const chartWidth = width - padding.left - padding.right;
        const chartHeight = height - padding.top - padding.bottom;

        // Y ekseni ölçeği (Maksimum değer çevrim süresinin biraz üstü)
        const maxY = Math.max(this.cycleTime * 1.15, ...stations.map(s => s.totalTime * 1.1));
        const scaleY = (val) => padding.top + chartHeight - (val / maxY) * chartHeight;

        // Izgara çizgileri ve Y ekseni etiketleri
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.07)';
        ctx.fillStyle = '#94a3b8';
        ctx.font = '11px sans-serif';
        ctx.textAlign = 'right';

        const ySteps = 5;
        for (let i = 0; i <= ySteps; i++) {
            const val = Math.round((maxY / ySteps) * i);
            const y = scaleY(val);

            ctx.beginPath();
            ctx.moveTo(padding.left, y);
            ctx.lineTo(width - padding.right, y);
            ctx.stroke();

            ctx.fillText(`${val}s`, padding.left - 10, y + 4);
        }

        // Çevrim Süresi (C) Kırmızı Kesikli Çizgisi
        const cycleY = scaleY(this.cycleTime);
        ctx.save();
        ctx.strokeStyle = '#ef4444';
        ctx.lineWidth = 2;
        ctx.setLineDash([6, 4]);
        ctx.beginPath();
        ctx.moveTo(padding.left, cycleY);
        ctx.lineTo(width - padding.right, cycleY);
        ctx.stroke();
        ctx.restore();

        // Çevrim süresi etiketi
        ctx.fillStyle = '#ef4444';
        ctx.font = 'bold 11px sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText(`C = ${this.cycleTime}s (Çevrim Süresi)`, padding.left + 10, cycleY - 6);

        // Barlar
        const barWidth = Math.min(65, (chartWidth / stations.length) * 0.65);
        const gap = chartWidth / stations.length;

        stations.forEach((st, idx) => {
            const x = padding.left + (idx * gap) + (gap - barWidth) / 2;
            let currentBottom = padding.top + chartHeight;

            // İstasyondaki görevleri yığılmış (stacked) bloklar olarak çiz
            st.tasks.forEach((task, tIdx) => {
                const taskHeight = (task.time / maxY) * chartHeight;
                const taskY = currentBottom - taskHeight;

                const baseColor = this.stationColors[(st.id - 1) % this.stationColors.length];

                ctx.fillStyle = baseColor;
                ctx.beginPath();
                ctx.rect(x, taskY, barWidth, taskHeight);
                ctx.fill();

                // Blok çerçevesi
                ctx.strokeStyle = 'rgba(11, 17, 28, 0.6)';
                ctx.lineWidth = 1.5;
                ctx.strokeRect(x, taskY, barWidth, taskHeight);

                // Görev ID ve süresi metni (sığıyorsa)
                if (taskHeight >= 14) {
                    ctx.fillStyle = '#ffffff';
                    ctx.font = 'bold 10px sans-serif';
                    ctx.textAlign = 'center';
                    ctx.fillText(`${task.id} (${task.time}s)`, x + barWidth / 2, taskY + taskHeight / 2 + 3);
                }

                currentBottom = taskY;
            });

            // Boş Zaman (Idle Time) Çizimi (Şeffaf tonda üst kısım)
            if (st.idleTime > 0) {
                const idleHeight = (st.idleTime / maxY) * chartHeight;
                const idleY = currentBottom - idleHeight;

                ctx.fillStyle = 'rgba(255, 255, 255, 0.05)';
                ctx.fillRect(x, idleY, barWidth, idleHeight);

                ctx.strokeStyle = 'rgba(255, 255, 255, 0.15)';
                ctx.setLineDash([3, 3]);
                ctx.strokeRect(x, idleY, barWidth, idleHeight);
                ctx.setLineDash([]);
            }

            // X Ekseni İstasyon Etiketi
            ctx.fillStyle = '#e2e8f0';
            ctx.font = 'bold 12px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(`İst. ${st.id}`, x + barWidth / 2, height - padding.bottom + 20);

            // İstasyon Toplam Süresi
            ctx.font = '11px monospace';
            ctx.fillStyle = st.totalTime > this.cycleTime ? '#ef4444' : '#10b981';
            ctx.fillText(`${st.totalTime}s`, x + barWidth / 2, height - padding.bottom + 35);
        });
    },

    /**
     * Grafik 2: Öncelik Ağı Şeması (Precedence Network Diagram)
     */
    renderPrecedenceChart() {
        const canvas = document.getElementById('alb-network-canvas');
        if (!canvas) return;

        const ctx = canvas.getContext('2d');
        const width = canvas.width;
        const height = canvas.height;

        ctx.clearRect(0, 0, width, height);

        if (!this.tasks || this.tasks.length === 0) return;

        // 1. Görevlerin katmanlarını (Levels / Ranks) hesapla
        const levels = {};
        const getLevel = (taskId) => {
            if (levels[taskId] !== undefined) return levels[taskId];
            const t = this.tasks.find(x => x.id === taskId);
            if (!t || t.preds.length === 0) {
                levels[taskId] = 0;
                return 0;
            }
            let maxPredLevel = 0;
            t.preds.forEach(p => {
                maxPredLevel = Math.max(maxPredLevel, getLevel(p) + 1);
            });
            levels[taskId] = maxPredLevel;
            return maxPredLevel;
        };

        this.tasks.forEach(t => getLevel(t.id));

        const maxLevel = Math.max(0, ...Object.values(levels));
        const levelGroups = [];
        for (let l = 0; l <= maxLevel; l++) {
            levelGroups.push([]);
        }

        this.tasks.forEach(t => {
            const lvl = levels[t.id] || 0;
            levelGroups[lvl].push(t);
        });

        // 2. Düğüm koordinatlarını hesapla
        const nodePositions = {};
        const padding = { top: 35, right: 50, bottom: 35, left: 50 };
        const drawWidth = width - padding.left - padding.right;
        const drawHeight = height - padding.top - padding.bottom;

        const xStep = maxLevel > 0 ? drawWidth / maxLevel : drawWidth / 2;

        levelGroups.forEach((group, lvl) => {
            const x = padding.left + (lvl * xStep);
            const yStep = drawHeight / (group.length + 1);

            group.forEach((task, idx) => {
                const y = padding.top + (idx + 1) * yStep;
                nodePositions[task.id] = { x, y };
            });
        });

        // 3. Okları (Bağlantı Çizgilerini) Çiz
        ctx.lineWidth = 1.8;
        this.tasks.forEach(task => {
            const targetPos = nodePositions[task.id];
            if (!targetPos) return;

            task.preds.forEach(predId => {
                const sourcePos = nodePositions[predId];
                if (!sourcePos) return;

                ctx.strokeStyle = 'rgba(255, 255, 255, 0.25)';
                ctx.beginPath();
                ctx.moveTo(sourcePos.x, sourcePos.y);
                ctx.lineTo(targetPos.x, targetPos.y);
                ctx.stroke();

                // Ok Ucu (Arrow Head)
                const angle = Math.atan2(targetPos.y - sourcePos.y, targetPos.x - sourcePos.x);
                const nodeRadius = 22;
                const arrowX = targetPos.x - nodeRadius * Math.cos(angle);
                const arrowY = targetPos.y - nodeRadius * Math.sin(angle);

                ctx.fillStyle = 'rgba(255, 255, 255, 0.4)';
                ctx.beginPath();
                ctx.moveTo(arrowX, arrowY);
                ctx.lineTo(arrowX - 8 * Math.cos(angle - Math.PI / 6), arrowY - 8 * Math.sin(angle - Math.PI / 6));
                ctx.lineTo(arrowX - 8 * Math.cos(angle + Math.PI / 6), arrowY - 8 * Math.sin(angle + Math.PI / 6));
                ctx.closePath();
                ctx.fill();
            });
        });

        // 4. Düğümleri (Nodes) Çiz
        const nodeRadius = 20;
        this.tasks.forEach(task => {
            const pos = nodePositions[task.id];
            if (!pos) return;

            const stNum = this.results.taskStationMap[task.id] || 1;
            const color = this.stationColors[(stNum - 1) % this.stationColors.length];

            // Dış Halka & Arka Plan
            ctx.beginPath();
            ctx.arc(pos.x, pos.y, nodeRadius, 0, Math.PI * 2);
            ctx.fillStyle = '#0f172a';
            ctx.fill();
            ctx.strokeStyle = color;
            ctx.lineWidth = 3;
            ctx.stroke();

            // Görev ID Metni
            ctx.fillStyle = '#ffffff';
            ctx.font = 'bold 13px sans-serif';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(task.id, pos.x, pos.y - 3);

            // Görev Süresi Rozeti (Küçük)
            ctx.fillStyle = '#94a3b8';
            ctx.font = '9px monospace';
            ctx.fillText(`${task.time}s`, pos.x, pos.y + 9);
        });
    },

    /**
     * Boş Ekran Durumu
     */
    renderEmpty() {
        const tbody = document.getElementById('alb-tasks-tbody');
        if (tbody) {
            tbody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-muted); padding: 2rem;">Henüz görev eklenmedi.</td></tr>`;
        }
    },

    /**
     * Dil Güncellemesi
     */
    updateLanguage() {
        this.renderTable();
        this.renderResults();
        this.renderWorkloadChart();
        this.renderPrecedenceChart();
    },

    /**
     * Dinamik Excel (.xlsx) Dışa Aktarımı
     */
    async exportToExcel() {
        if (!this.tasks || this.tasks.length === 0) {
            Toast.error(AppState.currentLang === 'TR' ? 'Dışa aktarılacak görev verisi yok!' : 'No tasks to export!');
            return;
        }

        const r = this.results;
        const lang = AppState.currentLang;

        const defaultFileName = `Montaj_Hatti_Dengeleme_${new Date().toISOString().split('T')[0]}.xlsx`;

        let savePath = null;
        if (window.electronAPI && window.electronAPI.saveFile) {
            savePath = await window.electronAPI.saveFile(defaultFileName, [{ name: 'Excel Files', extensions: ['xlsx'] }]);
        }

        if (!savePath) return;

        // Excel Veri Matrisi Oluştur
        const matrix = [
            ['MONTAJ HATTI DENGELEME VE İSTASYON VERİMLİLİK RAPORU'],
            ['Tarih:', new Date().toLocaleDateString(), 'Çevrim Süresi (sn):', this.cycleTime],
            [''],
            ['--- HAT PERFORMANS GÖSTERGELERİ (KPIS) ---'],
            ['Teorik Asgari İstasyon Sayısı (K_min):', r.theoreticalMinStations, ''],
            ['Gerçekleşen İstasyon Sayısı (K):', r.actualStations, ''],
            ['Hat Dengeleme Verimliliği (%):', `=ROUND((E2/(${r.actualStations}*D2))*100, 2)`],
            ['Denge Kaybı / Boş Zaman Oranı (%):', `=100-B7`],
            ['Toplam Boş Zaman (sn):', `=(${r.actualStations}*D2)-E2`],
            ['Yumuşaklık İndeksi (SI):', Number(r.smoothnessIndex.toFixed(2))],
            [''],
            ['--- GÖREV LİSTESİ VE KONUMSAL AĞIRLIK (RPW) TABLOSU ---'],
            ['Görev Kodu', 'Görev Açıklaması', 'Görev Süresi (sn)', 'Öncül Görevler', 'Konumsal Ağırlık (PW)', 'Atanan İstasyon']
        ];

        this.tasks.forEach(t => {
            matrix.push([
                t.id,
                t.name,
                t.time,
                t.preds.length > 0 ? t.preds.join(', ') : '-',
                r.pwMap[t.id] || t.time,
                r.taskStationMap[t.id] || 1
            ]);
        });

        // Toplam görev süresi hücresi (E2 formülü için referans)
        const taskStartRow = 14;
        const taskEndRow = taskStartRow + this.tasks.length - 1;
        matrix[1].push('Toplam İş İçeriği (sn):', `=SUM(C${taskStartRow}:C${taskEndRow})`);

        // İstasyon Özet Tablosu Ekle
        matrix.push(['']);
        matrix.push(['--- İSTASYON İŞ YÜKÜ DAĞILIMI ---']);
        matrix.push(['İstasyon No', 'Atanan Görevler', 'İstasyon Süresi (sn)', 'Boş Zaman (sn)', 'Doluluk Oranı (%)']);

        r.stations.forEach(st => {
            const taskList = st.tasks.map(t => t.id).join(' + ');
            matrix.push([
                `İstasyon ${st.id}`,
                taskList,
                st.totalTime,
                `=MAX(0, D$2-C${matrix.length + 1})`,
                `=ROUND((C${matrix.length + 1}/D$2)*100, 1)`
            ]);
        });

        try {
            if (window.electronAPI && window.electronAPI.writeFile) {
                await window.electronAPI.writeFile(savePath, matrix, {
                    sheetName: 'Hat Dengeleme Raporu',
                    headerRows: [1, 4, 12, taskEndRow + 2],
                    colWidths: [18, 32, 18, 20, 22, 18]
                });
                Toast.success(lang === 'TR' ? 'Excel raporu başarıyla kaydedildi!' : 'Excel report exported successfully!');
            }
        } catch (err) {
            Toast.error(`Dışa aktarma hatası: ${err.message}`);
        }
    }
};
