// IE-Excel Pro v3.0 — Global State Yönetimi
// Tüm modüller tarafından paylaşılan uygulama durumu

const AppState = {
    // Dil ve ayırıcı ayarları
    currentLang: 'TR',          // 'TR' veya 'EN'
    currentSeparator: ';',      // TR: ';', EN: ','

    // Aktif tab ve hesaplayıcı
    activeTab: 'welcome',       // Varsayılan hoşgeldin ekranı
    activeCalc: 'oee',          // IE Hesaplayıcıları alt tab

    // Excel dosya durumu
    loadedExcelData: null,      // Node'dan parse edilen workbook verisi
    activeSheetIndex: 0,
    isDesktop: false,

    // Lisans durumu (Premium / Free)
    isPremium: false,
    licenseKey: null,
    licenseExpiry: null,

    // Arama ayarları
    lookupSource: 'static',     // 'static' veya 'loaded'
    currentLookupType: 'vlookup',
    currentAdvType: 'index-match',

    // IE hesaplayıcı verileri
    calcData: {
        oee: null,
        eoq: null,
        forecast: null,
        pert: null,
        queue: null,
        capability: null,
        ergo: null
    },

    // Kullanıcı tercihleri (electron-store ile senkronize)
    preferences: {
        theme: 'dark',              // 'dark' veya 'light'
        currentLang: 'TR',          // 'TR' veya 'EN'
        favoriteTemplates: [],      // Favori şablon key'leri
        recentFiles: [],            // Son açılan dosyalar [{path, name, date}]
        sidebarCollapsed: false,
        onboardingCompleted: false
    },

    // Olay dinleyicileri
    _listeners: {},

    // State değişikliğini dinle
    on(event, callback) {
        if (!this._listeners[event]) {
            this._listeners[event] = [];
        }
        this._listeners[event].push(callback);
    },

    // Dinleyiciyi kaldır (bellek sızıntısını önler)
    off(event, callback) {
        if (!this._listeners[event]) return;
        this._listeners[event] = this._listeners[event].filter(cb => cb !== callback);
    },

    // Olay tetikle
    emit(event, data) {
        if (this._listeners[event]) {
            this._listeners[event].forEach(cb => cb(data));
        }
    },

    // Dil değiştir
    setLanguage(lang) {
        this.currentLang = lang;
        this.currentSeparator = lang === 'EN' ? ',' : ';';
        this.preferences.currentLang = lang;
        this.emit('languageChanged', { lang, separator: this.currentSeparator });
        this.savePreferences();
    },

    // Tema değiştir
    setTheme(theme) {
        this.preferences.theme = theme;
        document.documentElement.setAttribute('data-theme', theme);
        this.emit('themeChanged', theme);
        this.savePreferences();
    },

    // Aktif tab değiştir
    setActiveTab(tabId) {
        this.activeTab = tabId;
        this.emit('tabChanged', tabId);
    },

    // Excel verisi yükle
    setExcelData(data) {
        this.loadedExcelData = data;
        this.activeSheetIndex = 0;
        this.emit('excelDataLoaded', data);
    },

    // Excel verisini temizle
    clearExcelData() {
        this.loadedExcelData = null;
        this.activeSheetIndex = 0;
        this.emit('excelDataCleared');
    },

    // Favori şablon ekle/çıkar
    toggleFavoriteTemplate(templateKey) {
        const idx = this.preferences.favoriteTemplates.indexOf(templateKey);
        if (idx > -1) {
            this.preferences.favoriteTemplates.splice(idx, 1);
        } else {
            this.preferences.favoriteTemplates.push(templateKey);
        }
        this.emit('favoritesChanged', this.preferences.favoriteTemplates);
        this.savePreferences();
    },

    // Son dosya ekle
    addRecentFile(filePath, fileName) {
        // Varsa öncekini kaldır
        this.preferences.recentFiles = this.preferences.recentFiles.filter(f => f.path !== filePath);
        // Başa ekle
        this.preferences.recentFiles.unshift({
            path: filePath,
            name: fileName,
            date: new Date().toISOString()
        });
        // Maksimum 10 dosya tut
        if (this.preferences.recentFiles.length > 10) {
            this.preferences.recentFiles = this.preferences.recentFiles.slice(0, 10);
        }
        this.emit('recentFilesChanged', this.preferences.recentFiles);
        this.savePreferences();
    },

    // Tercihleri yerel depoya kaydet
    async savePreferences() {
        if (this.isDesktop && window.electronAPI && window.electronAPI.storeSet) {
            await window.electronAPI.storeSet('preferences', this.preferences);
        } else {
            try {
                localStorage.setItem('ie-excel-prefs', JSON.stringify(this.preferences));
            } catch (e) { /* localStorage unavailable */ }
        }
    },

    // Tercihleri yerel depodan yükle
    async loadPreferences() {
        let prefs = null;
        if (this.isDesktop && window.electronAPI && window.electronAPI.storeGet) {
            prefs = await window.electronAPI.storeGet('preferences');
        } else {
            try {
                const raw = localStorage.getItem('ie-excel-prefs');
                if (raw) prefs = JSON.parse(raw);
            } catch (e) { /* localStorage unavailable */ }
        }

        if (prefs) {
            Object.assign(this.preferences, prefs);
            if (this.preferences.currentLang) {
                this.currentLang = this.preferences.currentLang;
                this.currentSeparator = this.currentLang === 'EN' ? ',' : ';';
            }
        }

        // Tema uygula
        document.documentElement.setAttribute('data-theme', this.preferences.theme);
    },

    // Lisans durumunu yükle
    async loadLicenseStatus() {
        try {
            if (this.isDesktop && window.electronAPI && window.electronAPI.getLicenseStatus) {
                const status = await window.electronAPI.getLicenseStatus();
                this.isPremium = status?.isPremium || false;
                this.licenseKey = status?.key || null;
                this.licenseExpiry = status?.expiry || null;
            } else {
                // Web fallback — localStorage'dan oku
                try {
                    const raw = localStorage.getItem('ie-excel-license');
                    if (raw) {
                        const data = JSON.parse(raw);
                        this.isPremium = data?.isPremium || false;
                        this.licenseKey = data?.key || null;
                    }
                } catch (e) { /* localStorage unavailable */ }
            }
            this.emit('licenseChanged', this.isPremium);
        } catch (e) {
            this.isPremium = false;
            this.emit('licenseChanged', false);
        }
    },

    // Premium durumunu güncelle
    setPremium(isPremium, key, expiry) {
        this.isPremium = isPremium;
        this.licenseKey = key || null;
        this.licenseExpiry = expiry || null;
        this.emit('licenseChanged', isPremium);
    }
};
