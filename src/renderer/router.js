// IE-Excel Pro v3.0 — Router (Tab Navigasyon)
// Sidebar tab değişimi, welcome ekranı ve global arama yönlendirmesi

const Router = {
    _navItems: null,
    _tabPanels: null,
    _searchSelectedIndex: -1,

    /**
     * Router'ı başlat
     */
    init() {
        this._navItems = document.querySelectorAll('.nav-item');
        this._tabPanels = document.querySelectorAll('.tab-panel');

        // Sidebar butonlarına event listener ekle
        this._navItems.forEach(item => {
            item.addEventListener('click', () => {
                const tabId = item.getAttribute('data-tab');
                this.navigateTo(tabId);
            });
        });

        // Ctrl+K global arama kısayolu ve Esc ile kapatma
        document.addEventListener('keydown', (e) => {
            if ((e.ctrlKey || e.metaKey) && e.key === 'k') {
                e.preventDefault();
                this.toggleSearch();
            }
            if (e.key === 'Escape') {
                this.closeSearch();
            }
        });

        // Arama dışı tıklamada modalı kapat
        const searchModal = document.getElementById('search-modal');
        if (searchModal) {
            searchModal.addEventListener('click', (e) => {
                if (e.target === searchModal) {
                    this.closeSearch();
                }
            });
        }

        // Arama kutusu girdileri ve klavye kontrolleri
        const searchInput = document.getElementById('global-search-input');
        if (searchInput) {
            searchInput.addEventListener('input', (e) => {
                this._renderSearchResults(e.target.value);
            });

            searchInput.addEventListener('keydown', (e) => {
                const items = document.querySelectorAll('.search-result-item');
                if (items.length === 0) return;

                if (e.key === 'ArrowDown') {
                    e.preventDefault();
                    this._searchSelectedIndex = (this._searchSelectedIndex + 1) % items.length;
                    this._updateSearchSelection(items);
                } else if (e.key === 'ArrowUp') {
                    e.preventDefault();
                    this._searchSelectedIndex = (this._searchSelectedIndex - 1 + items.length) % items.length;
                    this._updateSearchSelection(items);
                } else if (e.key === 'Enter') {
                    e.preventDefault();
                    if (this._searchSelectedIndex >= 0 && this._searchSelectedIndex < items.length) {
                        items[this._searchSelectedIndex].click();
                    }
                }
            });
        }

        // Varsayılan tab: welcome (Ana Sayfa)
        const initialTab = 'welcome';
        this.navigateTo(initialTab, false);
    },

    /**
     * Belirtilen tab'a git
     * @param {string} tabId - Tab tanımlayıcısı (örn: 'welcome', 'simulator', 'vlookup')
     * @param {boolean} animate - Animasyon uygula (varsayılan: true)
     */
    navigateTo(tabId, animate = true) {
        // Premium gate kontrolü
        if (typeof License !== 'undefined' && !License.checkAccess(tabId)) {
            License.showPaywall(tabId);
            return;
        }

        // Nav items aktifliğini güncelle
        this._navItems.forEach(nav => nav.classList.remove('active'));
        this._tabPanels.forEach(panel => panel.classList.remove('active'));

        // Aktif nav'ı bul ve işaretle
        const activeNavItem = document.querySelector(`.nav-item[data-tab="${tabId}"]`);
        if (activeNavItem) {
            activeNavItem.classList.add('active');
        }

        // Aktif panel'i göster
        const tabPanelId = `tab-${tabId}`;
        const targetPanel = document.getElementById(tabPanelId);
        if (targetPanel) {
            if (animate) {
                targetPanel.style.animation = 'none';
                targetPanel.offsetHeight; // Reflow tetikle
                targetPanel.style.animation = '';
            }
            targetPanel.classList.add('active');
        }

        // State güncelle
        AppState.setActiveTab(tabId);
    },

    /**
     * Global arama kutusunu aç/kapat
     */
    toggleSearch() {
        const searchModal = document.getElementById('search-modal');
        if (searchModal) {
            const isVisible = !searchModal.classList.contains('hidden');
            if (isVisible) {
                this.closeSearch();
            } else {
                this.openSearch();
            }
        }
    },

    openSearch() {
        const searchModal = document.getElementById('search-modal');
        if (searchModal) {
            searchModal.classList.remove('hidden');
            const searchInput = document.getElementById('global-search-input');
            if (searchInput) {
                searchInput.value = '';
                searchInput.focus();
                this._renderSearchResults('');
            }
        }
    },

    closeSearch() {
        const searchModal = document.getElementById('search-modal');
        if (searchModal) {
            searchModal.classList.add('hidden');
        }
    },

    /**
     * Arama sonuçlarını render et
     */
    _renderSearchResults(query) {
        const container = document.getElementById('search-results');
        if (!container) return;

        const allItems = this._getSearchableItems();
        const lowerQuery = query.toLowerCase().trim();

        let results;
        if (!lowerQuery) {
            // Boş arama — popüler öğeleri göster
            results = allItems.slice(0, 8);
        } else {
            // Fuzzy arama
            results = allItems.filter(item => {
                return item.name.toLowerCase().includes(lowerQuery) ||
                       item.description.toLowerCase().includes(lowerQuery) ||
                       (item.keywords && item.keywords.some(k => k.toLowerCase().includes(lowerQuery)));
            }).slice(0, 10);
        }

        if (results.length === 0) {
            container.innerHTML = '<div class="search-empty">Sonuç bulunamadı</div>';
            this._searchSelectedIndex = -1;
            return;
        }

        this._searchSelectedIndex = 0; // İlk öğe varsayılan seçili

        container.innerHTML = results.map((item, index) => `
            <div class="search-result-item ${index === 0 ? 'selected' : ''}" data-tab="${item.tab}" data-action="${item.action || ''}">
                <div class="search-result-icon">${item.icon}</div>
                <div class="search-result-info">
                    <div class="search-result-name">${item.name}${item.premium && !AppState.isPremium ? ' <span class="pro-badge-inline">PRO</span>' : ''}</div>
                    <div class="search-result-desc">${item.description}</div>
                </div>
                <div class="search-result-tag">${item.category}</div>
            </div>
        `).join('');

        // Tıklama olayları
        container.querySelectorAll('.search-result-item').forEach(el => {
            el.addEventListener('click', () => {
                const tab = el.getAttribute('data-tab');
                const isPremiumItem = el.querySelector('.pro-badge-inline') !== null;

                if (isPremiumItem && !AppState.isPremium) {
                    License.showPaywall(tab);
                    this.closeSearch();
                    return;
                }

                if (tab) {
                    this.navigateTo(tab);
                    this.closeSearch();
                }
            });
        });
    },

    /**
     * Klavye ile gezinirken seçimi güncelle
     */
    _updateSearchSelection(items) {
        items.forEach((item, index) => {
            if (index === this._searchSelectedIndex) {
                item.classList.add('selected');
                item.scrollIntoView({ block: 'nearest' });
            } else {
                item.classList.remove('selected');
            }
        });
    },

    /**
     * Aranabilir tüm öğelerin listesini döndür
     */
    _getSearchableItems() {
        return [
            // Modüller
            { name: 'Hücre Sabitleme Simülatörü', description: 'Excel hücre referanslarını görsel olarak öğrenin', icon: '📊', tab: 'simulator', category: 'Modül', keywords: ['$', 'dolar', 'sabit', 'relative', 'absolute'] },
            { name: 'Excel Bağlantı & Veri', description: 'Excel dosyası yükleyin ve verileri görüntüleyin', icon: '📁', tab: 'excel-conn', category: 'Modül', keywords: ['dosya', 'yükle', 'içe aktar', 'import'] },
            { name: 'DÜŞEYARA / ÇAPRAZARA', description: 'VLOOKUP ve XLOOKUP formül sihirbazı', icon: '🔍', tab: 'vlookup', category: 'Modül', keywords: ['vlookup', 'xlookup', 'arama', 'lookup'] },
            { name: 'EĞER (IF) Sihirbazı', description: 'Koşullu formüller oluşturun', icon: '❓', tab: 'logic', category: 'Modül', keywords: ['if', 'koşul', 'mantık', 'karar'] },
            { name: 'Gelişmiş Arama & Hesaplama', description: 'INDEX-MATCH, SUMIFS, COUNTIFS', icon: '📋', tab: 'advanced-lookup', category: 'Modül', keywords: ['index', 'match', 'sumifs', 'countifs', 'çoketopla'], premium: true },
            { name: 'Formül Sözlüğü', description: 'Tüm Excel formüllerinin TR/EN karşılıkları', icon: '📖', tab: 'dictionary', category: 'Modül', keywords: ['sözlük', 'formül', 'çeviri'] },
            { name: 'Hata Çözüm Kılavuzu', description: 'Excel hata kodları ve çözümleri', icon: '⚠️', tab: 'errors', category: 'Modül', keywords: ['hata', '#N/A', '#REF', '#VALUE', 'error'] },
            { name: 'Şablon Kütüphanesi', description: '35+ hazır IE Excel şablonu', icon: '📄', tab: 'templates', category: 'Modül', keywords: ['şablon', 'template', 'indir'] },

            // IE Hesaplayıcıları
            { name: 'OEE Hesaplayıcı', description: 'Toplam Ekipman Etkinliği hesabı', icon: '⚙️', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['oee', 'ekipman', 'etkinlik', 'availability'] },
            { name: 'EOQ Hesaplayıcı', description: 'Ekonomik Sipariş Miktarı', icon: '📦', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['eoq', 'sipariş', 'stok', 'envanter'] },
            { name: 'Tahmin (Forecast)', description: 'Basit hareketli ortalama ile talep tahmini', icon: '📈', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['forecast', 'tahmin', 'talep', 'ortalama'] },
            { name: 'PERT Analizi', description: 'Proje iş süresi tahminleme', icon: '📐', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['pert', 'proje', 'süre', 'iyimser', 'kötümser'], premium: true },
            { name: 'Kuyruk Modeli (M/M/c)', description: 'Çoklu sunucu kuyruk sistemi analizi', icon: '🔄', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['kuyruk', 'queue', 'bekleme', 'servis'], premium: true },
            { name: 'Zaman Etüdü & Standart Süre', description: 'Çevrim süresi gözlem analizi, tempo ve tolerans hesabı', icon: '⏱️', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['zaman', 'etüdü', 'time', 'study', 'tempo', 'tolerans', 'standart'], premium: true },
            { name: 'İş Sıralama & Çizelgeleme', description: 'Mühendislik iş sıralama ve Johnson kuralı', icon: '🗓️', tab: 'ie-calcs', category: 'Hesaplayıcı', keywords: ['sıralama', 'çizelgeleme', 'johnson', 'spt', 'lpt', 'edd', 'scheduling'], premium: true },

            // Yeni modüller (v2.0)
            { name: 'Veri Temizleme', description: 'Excel verilerinizi temizleyin ve düzenleyin', icon: '🧹', tab: 'data-cleaner', category: 'Araç', keywords: ['temizleme', 'cleaning', 'duplikasyon', 'boşluk'] },
            { name: 'Grafik Önerileri', description: 'Verilerinize en uygun grafik türünü öğrenin', icon: '📊', tab: 'chart-advisor', category: 'Araç', keywords: ['grafik', 'chart', 'bar', 'line', 'pie'], premium: true },
            { name: 'Formül Denetçisi', description: 'Formüllerinizi analiz edin ve hataları tespit edin', icon: '🔍', tab: 'formula-audit', category: 'Araç', keywords: ['denetim', 'audit', 'döngüsel', 'circular'], premium: true },
            { name: 'Pareto / ABC Analizi', description: '80/20 kuralı ile ABC sınıflandırma', icon: '📊', tab: 'pareto-abc', category: 'Araç', keywords: ['pareto', 'abc', '80/20', 'sınıflandırma'], premium: true },
            { name: 'SPC Kontrol Grafikleri', description: 'İstatistiksel süreç kontrol grafikleri', icon: '📉', tab: 'spc-charts', category: 'Araç', keywords: ['spc', 'kontrol', 'x-bar', 'ucl', 'lcl'], premium: true },
            { name: 'AI Formül Sihirbazı', description: 'Yapay zeka ile doğal dilden Excel formülleri üretin', icon: '🧠', tab: 'ai-translator', category: 'Araç', keywords: ['ai', 'yapay zeka', 'translator', 'sihirbaz', 'üret', 'yaz', 'gemini'], premium: true },
            { name: 'Proses Yetenek Analizi (Cp/Cpk)', description: 'Cp, Cpk yetenek indeksleri ve normal dağılım grafiği', icon: '📉', tab: 'capability-analyst', category: 'Araç', keywords: ['yetenek', 'capability', 'cp', 'cpk', 'pp', 'ppk', 'six sigma', 'sigma'], premium: true },
            { name: 'Ergonomik Risk Analizi (RULA/REBA)', description: 'RULA ve REBA vücut duruş risk değerlendirme formları', icon: '🧘‍♀️', tab: 'ergo-risk', category: 'Araç', keywords: ['ergonomi', 'rula', 'reba', 'duruş', 'postür', 'ergonomic', 'risk', 'isg'], premium: true },
            { name: 'Çok Kriterli Karar Verme (AHP/TOPSIS)', description: 'AHP ve TOPSIS karar verme yöntemleri', icon: '📊', tab: 'decision-wizard', category: 'Araç', keywords: ['karar', 'ahp', 'topsis', 'seçim', 'kriter', 'alternatif', 'decision'], premium: true },
            { name: 'Değer Akışı Haritalama (VSM)', description: 'Yalın üretim değer akışı, Takt, PLT ve PCE analizi', icon: '🌿', tab: 'vsm-analyst', category: 'Araç', keywords: ['vsm', 'değer', 'akış', 'takt', 'pce', 'plt', 'israf', 'yalın'], premium: true },
            { name: 'Kaizen A3 Problem Çözme', description: '5 Neden, 6M Balık Kılçığı ve A3 problem çözme raporu', icon: '📋', tab: 'kaizen-a3', category: 'Araç', keywords: ['kaizen', 'a3', 'ishikawa', 'balık', 'kılçığı', '5whys', '5neden', 'problem', 'yalın'], premium: true },
            { name: 'Karbon Ayak İzi & Sürdürülebilirlik', description: 'GHG Kapsam 1-2-3 karbon ayak izi ve ağaç dengeleme analizi', icon: '🌱', tab: 'carbon-footprint', category: 'Araç', keywords: ['karbon', 'carbon', 'ghg', 'scope', 'kapsam', 'emisyon', 'ayak', 'izi', 'sürdürülebilirlik'], premium: true },
            { name: 'Kabul Örneklemesi (ANSI Z1.4)', description: 'ANSI/ASQ Z1.4 lot örnekleme, Ac/Re ve OC eğrisi risk analizi', icon: '🔍', tab: 'acceptance-sampling', category: 'Araç', keywords: ['kabul', 'örnekleme', 'sampling', 'ansi', 'asq', 'z1.4', 'aql', 'oc', 'kalite', 'lot'], premium: true }
        ];
    }
};
