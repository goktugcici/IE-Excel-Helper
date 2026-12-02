// IE-Excel Pro v3.0 — Lisans Kontrol ve Paywall Yönetim Modülü
// Renderer tarafında premium gate, paywall modal ve günlük kullanım sayacı yönetimi

const License = {
    // Premium kilidi gerektiren tab ID'leri
    PREMIUM_TABS: [
        'advanced-lookup',
        'chart-advisor',
        'formula-audit',
        'ai-translator',
        'pareto-abc',
        'spc-charts',
        'capability-analyst',
        'ergo-risk',
        'decision-wizard',
        'vsm-analyst',
        'kaizen-a3',
        'carbon-footprint',
        'acceptance-sampling',
        'monte-carlo',
        'line-balancing'
    ],

    // Kısıtlı erişim tab'ları (tamamen kilitli değil, limitli)
    LIMITED_TABS: [
        'ie-calcs',      // OEE/EOQ ücretsiz, gelişmiş hesaplayıcılar premium
        'templates',     // 5 şablon ücretsiz
        'dictionary'     // 50 formül ücretsiz
    ],

    // Free katman limitleri
    DAILY_FREE_LIMIT: 3,        // AI Formül Sihirbazı günlük kullanım
    FREE_TEMPLATE_LIMIT: 5,     // Ücretsiz şablon indirme sayısı
    FREE_DICTIONARY_LIMIT: 50,  // Ücretsiz sözlük formül sayısı

    // Premium hesaplayıcı alt tab'ları (ie-calcs içinde)
    PREMIUM_CALCS: ['pert', 'queue', 'time-study', 'scheduling'],

    /**
     * Admin veya geliştirici test anahtarı mı?
     * Yalnızca açık test modunda (window.IE_ALLOW_TEST_LICENSE === true) geçerlidir.
     */
    _isAdminKey(key) {
        if (typeof window === 'undefined' || window.IE_ALLOW_TEST_LICENSE !== true) return false;
        if (!key || typeof key !== 'string') return false;
        const upper = key.toUpperCase().trim();
        return upper.startsWith('IETEST-') || upper.startsWith('IEADMIN-');
    },

    /**
     * Modülü başlat
     */
    init() {
        // Sidebar ve Header Premium butonlarını bağla
        const premiumBtns = [
            document.getElementById('btn-premium-sidebar'),
            document.getElementById('btn-premium-header')
        ];
        premiumBtns.forEach(btn => {
            if (btn) {
                btn.addEventListener('click', () => {
                    if (AppState.isPremium) {
                        this.showLicenseInfo();
                    } else {
                        this.showActivationModal();
                    }
                });
            }
        });

        // Paywall modal butonlarını bağla
        const closePaywall = document.getElementById('btn-close-paywall');
        if (closePaywall) {
            closePaywall.addEventListener('click', () => this.hidePaywall());
        }

        const buyBtn = document.getElementById('btn-paywall-buy');
        if (buyBtn) {
            buyBtn.addEventListener('click', () => {
                // Lemon Squeezy satış sayfasını aç
                if (window.electronAPI && window.electronAPI.isDesktop && window.electronAPI.openExternal) {
                    window.electronAPI.openExternal('https://ie-excel.lemonsqueezy.com/checkout');
                } else {
                    window.open('https://ie-excel.lemonsqueezy.com/checkout', '_blank');
                }
            });
        }

        const activateFromPaywall = document.getElementById('btn-paywall-activate');
        if (activateFromPaywall) {
            activateFromPaywall.addEventListener('click', () => {
                this.hidePaywall();
                this.showActivationModal();
            });
        }

        // Paywall modal dışına tıklama
        const paywallModal = document.getElementById('paywall-modal');
        if (paywallModal) {
            paywallModal.addEventListener('click', (e) => {
                if (e.target === paywallModal) this.hidePaywall();
            });
        }

        // Lisans aktivasyon modal butonları
        const closeLicense = document.getElementById('btn-close-license');
        if (closeLicense) {
            closeLicense.addEventListener('click', () => this.hideActivationModal());
        }

        const cancelLicense = document.getElementById('btn-cancel-license');
        if (cancelLicense) {
            cancelLicense.addEventListener('click', () => this.hideActivationModal());
        }

        const activateBtn = document.getElementById('btn-activate-license');
        if (activateBtn) {
            activateBtn.addEventListener('click', () => this.handleActivation());
        }

        // Lisans modal dışına tıklama
        const licenseModal = document.getElementById('license-modal');
        if (licenseModal) {
            licenseModal.addEventListener('click', (e) => {
                if (e.target === licenseModal) this.hideActivationModal();
            });
        }

        // Enter ile aktivasyon
        const keyInput = document.getElementById('license-key-input');
        if (keyInput) {
            keyInput.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') this.handleActivation();
            });
        }

        // Deactivation butonu
        const deactivateBtn = document.getElementById('btn-deactivate-license');
        if (deactivateBtn) {
            deactivateBtn.addEventListener('click', () => this.handleDeactivation());
        }

        // Premium rozet ve kilit ikonlarını güncelle
        this.updatePremiumBadges();
        this.updateSidebarButton();

        // Periyodik lisans kontrolünü başlat
        this.startPeriodicCheck();

        // Lisans durumu değişikliklerini dinle
        AppState.on('licenseChanged', () => {
            this.updatePremiumBadges();
            this.updateSidebarButton();
        });
    },

    /**
     * Belirli bir sekmeye erişim hakkını kontrol et
     */
    checkAccess(tabId) {
        if (AppState.isPremium) return true;
        return !this.PREMIUM_TABS.includes(tabId);
    },

    /**
     * Paywall modalını göster
     */
    showPaywall(tabId) {
        const modal = document.getElementById('paywall-modal');
        if (!modal) return;

        // Tıklanan sekmeye göre özellik adını güncelle
        const featureNames = {
            TR: {
                'advanced-lookup': 'Gelişmiş Arama & Hesaplama',
                'chart-advisor': 'Grafik Önerileri',
                'formula-audit': 'Formül Denetçisi',
                'ai-translator': 'AI Formül Sihirbazı',
                'pareto-abc': 'Pareto / ABC Analizi',
                'spc-charts': 'SPC Kontrol Grafikleri',
                'capability-analyst': 'Proses Yetenek Analizi (Cp/Cpk)',
                'ergo-risk': 'Ergonomik Risk Analizi (RULA/REBA)',
                'ie-calcs': 'Gelişmiş IE Hesaplayıcıları',
                'templates': 'Tam Şablon Kütüphanesi',
                'decision-wizard': 'Çok Kriterli Karar Verme (AHP & TOPSIS)',
                'vsm-analyst': 'Değer Akışı Haritalama (VSM)',
                'kaizen-a3': 'Kaizen A3 Problem Çözme',
                'carbon-footprint': 'Karbon Ayak İzi & Sürdürülebilirlik',
                'acceptance-sampling': 'Kabul Örneklemesi (ANSI Z1.4)',
                'monte-carlo': 'Monte Carlo Risk ve Belirsizlik Simülatörü',
                'line-balancing': 'Montaj Hattı Dengeleme (RPW)'
            },
            EN: {
                'advanced-lookup': 'Advanced Search & Calculation',
                'chart-advisor': 'Chart Advisor',
                'formula-audit': 'Formula Auditor',
                'ai-translator': 'AI Formula Wizard',
                'pareto-abc': 'Pareto / ABC Analysis',
                'spc-charts': 'SPC Control Charts',
                'capability-analyst': 'Process Capability Analysis (Cp/Cpk)',
                'ergo-risk': 'Ergonomic Risk Analysis (RULA/REBA)',
                'ie-calcs': 'Advanced IE Calculators',
                'templates': 'Full Template Library',
                'decision-wizard': 'Multi-Criteria Decision Making (AHP & TOPSIS)',
                'vsm-analyst': 'Value Stream Mapping (VSM)',
                'kaizen-a3': 'Kaizen A3 Problem Solving',
                'carbon-footprint': 'Carbon Footprint & Sustainability',
                'acceptance-sampling': 'Acceptance Sampling (ANSI Z1.4)',
                'monte-carlo': 'Monte Carlo Risk & Uncertainty Simulator',
                'line-balancing': 'Assembly Line Balancing (RPW)'
            }
        };

        const lang = AppState.currentLang;
        const nameEl = document.getElementById('paywall-feature-name');
        if (nameEl) {
            nameEl.textContent = featureNames[lang]?.[tabId] || featureNames['TR'][tabId] || 'Premium Feature';
        }

        modal.classList.remove('hidden');
    },

    /**
     * Paywall modalını kapat
     */
    hidePaywall() {
        const modal = document.getElementById('paywall-modal');
        if (modal) modal.classList.add('hidden');
    },

    /**
     * Lisans aktivasyon modalını göster
     */
    showActivationModal() {
        const modal = document.getElementById('license-modal');
        if (!modal) return;

        // Mevcut lisans bilgisi varsa göster
        const keyInput = document.getElementById('license-key-input');
        const statusMsg = document.getElementById('license-status-msg');
        if (keyInput) keyInput.value = '';
        if (statusMsg) {
            statusMsg.classList.add('hidden');
            statusMsg.textContent = '';
        }

        // Deactivate butonunu premium ise göster
        const deactivateBtn = document.getElementById('btn-deactivate-license');
        if (deactivateBtn) {
            deactivateBtn.classList.toggle('hidden', !AppState.isPremium);
        }

        modal.classList.remove('hidden');
        if (keyInput) keyInput.focus();
    },

    /**
     * Lisans aktivasyon modalını kapat
     */
    hideActivationModal() {
        const modal = document.getElementById('license-modal');
        if (modal) modal.classList.add('hidden');
    },

    /**
     * Lisans bilgilerini göster (premium aktif iken)
     */
    showLicenseInfo() {
        this.showActivationModal();
        const statusMsg = document.getElementById('license-status-msg');
        const lang = AppState.currentLang;
        if (statusMsg) {
            statusMsg.classList.remove('hidden');
            statusMsg.className = 'license-status-msg license-status-success';
            const maskedKey = AppState.licenseKey ?
                AppState.licenseKey.substring(0, 8) + '••••••••' :
                (lang === 'TR' ? 'Aktif' : 'Active');
            statusMsg.innerHTML = lang === 'TR'
                ? `<span class="license-status-icon">✅</span> Premium Aktif — Anahtar: <code>${maskedKey}</code>`
                : `<span class="license-status-icon">✅</span> Premium Active — Key: <code>${maskedKey}</code>`;
        }
    },

    /**
     * Lisans aktivasyonunu işle
     */
    async handleActivation() {
        const keyInput = document.getElementById('license-key-input');
        const statusMsg = document.getElementById('license-status-msg');
        const activateBtn = document.getElementById('btn-activate-license');
        const lang = AppState.currentLang;

        if (!keyInput || !statusMsg) return;

        const key = keyInput.value.trim();
        if (!key) {
            statusMsg.classList.remove('hidden');
            statusMsg.className = 'license-status-msg license-status-error';
            statusMsg.innerHTML = lang === 'TR' 
                ? '<span class="license-status-icon">❌</span> Lütfen bir lisans anahtarı girin.'
                : '<span class="license-status-icon">❌</span> Please enter a license key.';
            return;
        }

        // Buton loading durumu
        if (activateBtn) {
            activateBtn.disabled = true;
            activateBtn.textContent = lang === 'TR' ? 'Doğrulanıyor...' : 'Verifying...';
        }

        try {
            let result;
            if (AppState.isDesktop && window.electronAPI && window.electronAPI.activateLicense) {
                result = await window.electronAPI.activateLicense(key);
            } else if (this._isAdminKey(key)) {
                result = { 
                    success: true, 
                    message: lang === 'TR' ? 'Admin / Test lisansı aktive edildi!' : 'Admin / Test license activated!' 
                };
                localStorage.setItem('ie-excel-license', JSON.stringify({ isPremium: true, key: key }));
            } else {
                result = { 
                    success: false, 
                    message: lang === 'TR' ? 'Masaüstü uygulamasında aktive edilmelidir.' : 'Must be activated in the desktop application.' 
                };
            }

            statusMsg.classList.remove('hidden');

            const setStatusText = (icon, msg) => {
                statusMsg.textContent = '';
                const iconEl = document.createElement('span');
                iconEl.className = 'license-status-icon';
                iconEl.textContent = icon;
                statusMsg.appendChild(iconEl);
                statusMsg.appendChild(document.createTextNode(` ${msg}`));
            };

            if (result && result.success) {
                statusMsg.className = 'license-status-msg license-status-success';
                setStatusText('✅', result.message);

                // State güncelle
                AppState.isPremium = true;
                AppState.licenseKey = key;
                AppState.emit('licenseChanged', true);

                // 1.5 saniye sonra modalı kapat
                setTimeout(() => {
                    this.hideActivationModal();
                    Toast.success(lang === 'TR' 
                        ? '🎉 Premium aktive edildi! Tüm özellikler kullanıma açıldı.'
                        : '🎉 Premium activated! All features unlocked.'
                    );
                }, 1500);
            } else {
                statusMsg.className = 'license-status-msg license-status-error';
                setStatusText('❌', (result && result.message) || 'Activation failed.');
            }
        } catch (e) {
            statusMsg.classList.remove('hidden');
            statusMsg.className = 'license-status-msg license-status-error';
            statusMsg.textContent = lang === 'TR'
                ? `❌ Bağlantı hatası: ${e.message}`
                : `❌ Connection error: ${e.message}`;
        } finally {
            if (activateBtn) {
                activateBtn.disabled = false;
                activateBtn.textContent = lang === 'TR' ? 'Aktive Et' : 'Activate';
            }
        }
    },

    /**
     * Lisans deaktivasyonunu işle
     */
    async handleDeactivation() {
        const lang = AppState.currentLang;
        const confirmMsg = lang === 'TR'
            ? 'Lisansınızı bu cihazdan kaldırmak istediğinizden emin misiniz?'
            : 'Are you sure you want to remove the license from this device?';

        if (!confirm(confirmMsg)) return;

        try {
            if (AppState.isDesktop && window.electronAPI && window.electronAPI.deactivateLicense) {
                await window.electronAPI.deactivateLicense();
            } else {
                localStorage.removeItem('ie-excel-license');
            }

            AppState.isPremium = false;
            AppState.licenseKey = null;
            AppState.licenseExpiry = null;
            AppState.emit('licenseChanged', false);

            this.hideActivationModal();
            Toast.info(lang === 'TR' ? 'Lisans bu cihazdan kaldırıldı.' : 'License removed from this device.');
        } catch (e) {
            Toast.error(lang === 'TR' ? 'Lisans kaldırma hatası: ' + e.message : 'License deactivation error: ' + e.message);
        }
    },

    /**
     * Sidebar nav butonlarına PRO rozeti ekle/kaldır
     */
    updatePremiumBadges() {
        this.PREMIUM_TABS.forEach(tabId => {
            const navItem = document.querySelector(`.nav-item[data-tab="${tabId}"]`);
            if (!navItem) return;

            // Mevcut rozeti temizle
            const existingBadge = navItem.querySelector('.pro-badge');
            if (existingBadge) existingBadge.remove();

            if (!AppState.isPremium) {
                // PRO rozeti ekle
                const badge = document.createElement('span');
                badge.className = 'pro-badge';
                badge.textContent = 'PRO';
                navItem.appendChild(badge);
                navItem.classList.add('premium-locked');
            } else {
                navItem.classList.remove('premium-locked');
            }
        });
    },

    /**
     * Sidebar premium butonunu güncelle
     */
    updateSidebarButton() {
        const btns = [
            document.getElementById('btn-premium-sidebar'),
            document.getElementById('btn-premium-header')
        ];
        const lang = AppState.currentLang;

        btns.forEach(btn => {
            if (!btn) return;
            if (AppState.isPremium) {
                btn.innerHTML = lang === 'TR'
                    ? '<span class="premium-icon">✓</span> Premium Aktif'
                    : '<span class="premium-icon">✓</span> Premium Active';
                btn.classList.add('premium-active');
                btn.classList.remove('premium-upgrade');
            } else {
                btn.innerHTML = lang === 'TR'
                    ? '<span class="premium-icon">⭐</span> Premium\'a Geç'
                    : '<span class="premium-icon">⭐</span> Upgrade to Pro';
                btn.classList.remove('premium-active');
                btn.classList.add('premium-upgrade');
            }
        });
    },

    /**
     * Günlük kullanım sayacını kontrol et
     */
    getDailyUsageCount(feature) {
        try {
            const today = new Date().toISOString().split('T')[0];
            const key = `ie-daily-${feature}-${today}`;
            const count = parseInt(localStorage.getItem(key) || '0', 10);
            return count;
        } catch (e) {
            return 0;
        }
    },

    /**
     * Günlük kullanım sayacını artır
     */
    incrementDailyUsage(feature) {
        try {
            const today = new Date().toISOString().split('T')[0];
            const key = `ie-daily-${feature}-${today}`;
            const count = this.getDailyUsageCount(feature) + 1;
            localStorage.setItem(key, count.toString());

            // Eski günlerin verilerini temizle (1 gün öncesinden eski)
            const yesterday = new Date(Date.now() - 86400000).toISOString().split('T')[0];
            const oldKey = `ie-daily-${feature}-${yesterday}`;
            localStorage.removeItem(oldKey);

            return count;
        } catch (e) {
            return 0;
        }
    },

    /**
     * Periyodik lisans kontrolünü başlat (uygulama açılışında)
     */
    startPeriodicCheck() {
        if (!AppState.isDesktop || !AppState.isPremium) return;
        const lang = AppState.currentLang;

        // 30 saniye sonra sessiz kontrol
        setTimeout(async () => {
            try {
                if (window.electronAPI && window.electronAPI.checkLicense) {
                    const result = await window.electronAPI.checkLicense();
                    if (result && result.revoked) {
                        AppState.isPremium = false;
                        AppState.licenseKey = null;
                        AppState.emit('licenseChanged', false);
                        Toast.error(lang === 'TR'
                            ? 'Lisansınız iptal edilmiş. Lütfen yeni bir lisans aktive edin.'
                            : 'Your license has been revoked. Please activate a new license.'
                        );
                    } else if (result && result.needsRevalidation) {
                        Toast.info(lang === 'TR'
                            ? 'Lisans doğrulaması için internet bağlantısı gerekiyor.'
                            : 'Internet connection required for license revalidation.'
                        );
                    }
                }
            } catch (e) {
                // Sessiz hata — periyodik kontrol başarısız
            }
        }, 30000);
    }
};
