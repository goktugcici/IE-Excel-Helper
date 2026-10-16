// IE-Excel Pro v2.0 — Welcome Module (welcome.js)
// Handles welcome page interactions, daily tips, and recent files listing

const Welcome = {
    tips: {
        TR: [
            "ÇAPRAZARA (XLOOKUP) formülü ile soldaki sütunlarda da arama yapabilirsiniz.",
            "Büyük veri kümelerinde DÜŞEYARA yerine İNDİS ve KAÇINCI kombinasyonunu kullanmak performansı artırır.",
            "Formüllerde hücre sabitlemek için F4 kısayol tuşunu kullanabilirsiniz ($ işaretlerini otomatik ekler).",
            "ÇOKETOPLA (SUMIFS) formülü ile birden fazla kritere göre toplam alabilirsiniz.",
            "OEE (Toplam Ekipman Etkinliği) = Kullanılabilirlik x Performans x Kalite oranlarının çarpımıdır.",
            "ABC Analizinde A sınıfı ürünler genellikle toplam cironun %80'ini oluşturur."
        ],
        EN: [
            "With XLOOKUP, you can perform search operations to the left columns as well.",
            "Using INDEX and MATCH combination instead of VLOOKUP in large datasets improves performance.",
            "Use the F4 shortcut key to cycle absolute/relative cell references (automatically adds $ signs).",
            "You can sum values based on multiple criteria using the SUMIFS formula.",
            "OEE (Overall Equipment Effectiveness) is calculated as Availability x Performance x Quality.",
            "In ABC Analysis, class A items usually represent 80% of total revenue/value."
        ]
    },

    init() {
        // Event listeners
        const searchBtn = document.getElementById('welcome-btn-search');
        if (searchBtn) {
            searchBtn.addEventListener('click', () => {
                Router.openSearch();
            });
        }

        const templatesBtn = document.getElementById('welcome-btn-templates');
        if (templatesBtn) {
            templatesBtn.addEventListener('click', () => {
                Router.navigateTo('templates');
            });
        }

        // Quick link cards routing
        document.querySelectorAll('.quick-link-item').forEach(item => {
            item.addEventListener('click', () => {
                const tab = item.getAttribute('data-tab');
                if (tab) {
                    Router.navigateTo(tab);
                }
            });
        });

        // Set initial random tip
        this.setRandomTip();

        // Listen for language changes to refresh the tip or welcome screen texts if needed
        AppState.on('languageChanged', () => {
            this.setRandomTip();
            this.renderRecentFiles();
        });

        // Listen for recent files changes
        AppState.on('recentFilesChanged', () => {
            this.renderRecentFiles();
        });

        // Initial render
        this.renderRecentFiles();
    },

    setRandomTip() {
        const lang = AppState.currentLang;
        const tipList = this.tips[lang] || this.tips['TR'];
        // Pick a tip based on current day
        const index = new Date().getDate() % tipList.length;
        const tipTextEl = document.getElementById('welcome-tip-text');
        if (tipTextEl) {
            tipTextEl.textContent = tipList[index];
        }
    },

    renderRecentFiles() {
        const container = document.getElementById('welcome-recent-files');
        if (!container) return;

        const files = AppState.preferences.recentFiles || [];
        const lang = AppState.currentLang;

        if (files.length === 0) {
            const noFilesText = I18n.getText('noRecentFiles', lang);
            container.innerHTML = `
                <div class="search-empty" style="padding: 1.5rem; font-size: 0.85rem;">
                    ${noFilesText}
                </div>
            `;
            return;
        }

        container.innerHTML = files.map(file => {
            const dateStr = this.formatDate(file.date, lang);
            return `
                <div class="recent-file-item" data-path="${file.path}">
                    <div class="recent-file-info">
                        <span class="recent-file-name">${file.name}</span>
                        <span class="recent-file-path">${file.path}</span>
                    </div>
                    <span class="recent-file-time">${dateStr}</span>
                </div>
            `;
        }).join('');

        // Event listener to open the recent file
        container.querySelectorAll('.recent-file-item').forEach(item => {
            item.addEventListener('click', async () => {
                const filePath = item.getAttribute('data-path');
                if (filePath && window.electronAPI) {
                    try {
                        Toast.info(lang === 'TR' ? "Dosya yükleniyor..." : "Loading file...");
                        const response = await window.electronAPI.readFile(filePath);
                        if (response && response.success) {
                            AppState.setExcelData(response.data);
                            AppState.addRecentFile(filePath, response.data.fileName);
                            Router.navigateTo('excel-conn');
                            Toast.success(lang === 'TR' ? "Excel dosyası başarıyla yüklendi!" : "Excel file loaded successfully!");
                        } else {
                            Toast.error((lang === 'TR' ? "Dosya okuma hatası: " : "File read error: ") + response.error);
                        }
                    } catch (err) {
                        Toast.error((lang === 'TR' ? "Hata: " : "Error: ") + err.message);
                    }
                }
            });
        });
    },

    formatDate(dateStr, lang) {
        try {
            const date = new Date(dateStr);
            const now = new Date();
            const diffMs = now - date;
            const diffMins = Math.floor(diffMs / 60000);
            const diffHours = Math.floor(diffMs / 3600000);

            if (diffMins < 1) {
                return lang === 'TR' ? 'Şimdi' : 'Just now';
            }
            if (diffMins < 60) {
                return lang === 'TR' ? `${diffMins} dakika önce` : `${diffMins}m ago`;
            }
            if (diffHours < 24) {
                return lang === 'TR' ? `${diffHours} saat önce` : `${diffHours}h ago`;
            }
            return date.toLocaleDateString(lang === 'TR' ? 'tr-TR' : 'en-US', {
                month: 'short',
                day: 'numeric',
                hour: '2-digit',
                minute: '2-digit'
            });
        } catch (e) {
            return '';
        }
    }
};

// Expose to global scope
window.Welcome = Welcome;
