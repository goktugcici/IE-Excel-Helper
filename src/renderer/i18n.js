// IE-Excel Pro v2.0 — Lokalizasyon Motoru (i18n)
// Türkçe ↔ İngilizce formül çevirisi ve UI metin desteği

const I18n = {
    // Formül çeviri tablosu — uzundan kısaya sıralı (greedy match önlemek için)
    formulaTranslations: [
        // 1. En uzun fonksiyonlar ve özel adlar
        { tr: 'STANDART.SAPMA.P', en: 'STDEV.P' },
        { tr: 'STANDART.SAPMA.S', en: 'STDEV.S' },
        { tr: 'YÜZDELİK.DİLİM.DAHİL', en: 'PERCENTILE.INC' },
        { tr: 'YÜZDELİK.DİLİM.HARİÇ', en: 'PERCENTILE.EXC' },
        { tr: 'BAĞ_DEĞ_DOLU_SAY', en: 'COUNTA' },
        { tr: 'ÇOKEĞERORTALAMA', en: 'AVERAGEIFS' },
        { tr: 'TAHMİN.DOĞRUSAL', en: 'FORECAST.LINEAR' },
        { tr: 'DEVRİK_DÖNÜŞÜM', en: 'TRANSPOSE' },
        { tr: 'YÜZDELİK.DİLİM', en: 'PERCENTILE' },
        { tr: 'METİNBİRLEŞTİR', en: 'TEXTJOIN' },
        { tr: 'ÇAPRAZKAÇINCI', en: 'XMATCH' },
        { tr: 'TAVANAYAVARLA', en: 'CEILING' },
        { tr: 'TABANAYAVARLA', en: 'FLOOR' },
        { tr: 'YUKARIYAVARLA', en: 'ROUNDUP' },
        { tr: 'METİNDENSONRA', en: 'TEXTAFTER' },
        { tr: 'AŞAĞIYAVARLA', en: 'ROUNDDOWN' },
        { tr: 'METİNDENÖNCE', en: 'TEXTBEFORE' },
        { tr: 'EĞERORTALAMA', en: 'AVERAGEIF' },
        { tr: 'TOPLA.ÇARPIM', en: 'SUMPRODUCT' },
        { tr: 'SAYIYAÇEVİR', en: 'VALUE' },
        { tr: 'KESMENOKTASI', en: 'INTERCEPT' },
        { tr: 'POISSON.DAĞ', en: 'POISSON.DIST' },
        { tr: 'BİNOM.DAĞ', en: 'BINOM.DIST' },
        { tr: 'NORM.S.DAĞ', en: 'NORM.S.DIST' },
        { tr: 'NORM.S.TERS', en: 'NORM.S.INV' },
        { tr: 'NORM.DAĞ', en: 'NORM.DIST' },
        { tr: 'NORM.TERS', en: 'NORM.INV' },
        { tr: 'BAĞ_DEĞ_SAY', en: 'COUNT' },
        { tr: 'METNEÇEVİR', en: 'TEXT' },
        { tr: 'ÇOKEĞERSAY', en: 'COUNTIFS' },
        { tr: 'KORELASYON', en: 'CORREL' },
        { tr: 'VARYANS.P', en: 'VAR.P' },
        { tr: 'VARYANS.S', en: 'VAR.S' },
        { tr: 'EHATALIYSA', en: 'ISERROR' },
        { tr: 'ESAYIYSA', en: 'ISNUMBER' },
        { tr: 'EMETİNSE', en: 'ISTEXT' },
        { tr: 'EBOŞSA', en: 'ISBLANK' },
        { tr: 'BENZERSİZ', en: 'UNIQUE' },
        { tr: 'YERİNEKOY', en: 'SUBSTITUTE' },
        { tr: 'BOŞLUKSAY', en: 'COUNTBLANK' },
        { tr: 'BİRLEŞTİR', en: 'CONCAT' },
        { tr: 'BÜYÜKHARF', en: 'UPPER' },
        { tr: 'KÜÇÜKHARF', en: 'LOWER' },
        { tr: 'TAMİŞGÜNÜ', en: 'NETWORKDAYS' },
        { tr: 'ÇAPRAZARA', en: 'XLOOKUP' },
        { tr: 'METİNBÖL', en: 'TEXTSPLIT' },
        { tr: 'DÜŞEYARA', en: 'VLOOKUP' },
        { tr: 'YATAYARA', en: 'HLOOKUP' },
        { tr: 'DÜŞEYYIĞ', en: 'VSTACK' },
        { tr: 'YATAYYIĞ', en: 'HSTACK' },
        { tr: 'EĞERHATA', en: 'IFERROR' },
        { tr: 'DEĞİŞTİR', en: 'REPLACE' },
        { tr: 'ORTALAMA', en: 'AVERAGE' },
        { tr: 'İLKBÜYÜK', en: 'PROPER' },
        { tr: 'KAREKÖK', en: 'SQRT' },
        { tr: 'EĞERSAY', en: 'COUNTIF' },
        { tr: 'TAMSAYI', en: 'INT' },
        { tr: 'UZUNLUK', en: 'LEN' },
        { tr: 'ÇOKEĞER', en: 'IFS' },
        { tr: 'KAÇINCI', en: 'MATCH' },
        { tr: 'PARÇAAL', en: 'MID' },
        { tr: 'YUVARLA', en: 'ROUND' },
        { tr: 'FİLTRE', en: 'FILTER' },
        { tr: 'SIRALA', en: 'SORT' },
        { tr: 'ETOPLA', en: 'SUMIF' },
        { tr: 'EĞERTOPLA', en: 'SUMIF' },
        { tr: 'İŞGÜNÜ', en: 'WORKDAY' },
        { tr: 'MUTLAK', en: 'ABS' },
        { tr: 'KUVVET', en: 'POWER' },
        { tr: 'MEDYAN', en: 'MEDIAN' },
        { tr: 'SOLDAN', en: 'LEFT' },
        { tr: 'SAĞDAN', en: 'RIGHT' },
        { tr: 'DAKİKA', en: 'MINUTE' },
        { tr: 'YANLIŞ', en: 'FALSE' },
        { tr: 'TAHMİN', en: 'FORECAST' },
        { tr: 'EĞİLİM', en: 'TREND' },
        { tr: 'ELEMAN', en: 'CHOOSE' },
        { tr: 'BUGÜN', en: 'TODAY' },
        { tr: 'ŞİMDİ', en: 'NOW' },
        { tr: 'TARİH', en: 'DATE' },
        { tr: 'DEĞİL', en: 'NOT' },
        { tr: 'DEĞİLSE', en: 'NOT' },
        { tr: 'BÜYÜK', en: 'LARGE' },
        { tr: 'KÜÇÜK', en: 'SMALL' },
        { tr: 'ÖZDEŞ', en: 'EXACT' },
        { tr: 'İNDİS', en: 'INDEX' },
        { tr: 'TOPLA', en: 'SUM' },
        { tr: 'DOĞRU', en: 'TRUE' },
        { tr: 'SATIRSAY', en: 'ROWS' },
        { tr: 'SÜTUNSAY', en: 'COLUMNS' },
        { tr: 'SATIR', en: 'ROW' },
        { tr: 'SÜTUN', en: 'COLUMN' },
        { tr: 'EĞİM', en: 'SLOPE' },
        { tr: 'YADA', en: 'OR' },
        { tr: 'KIRP', en: 'TRIM' },
        { tr: 'EĞER', en: 'IF' },
        { tr: 'SAAT', en: 'HOUR' },
        { tr: 'MAK', en: 'MAX' },
        { tr: 'MİN', en: 'MIN' },
        { tr: 'YIL', en: 'YEAR' },
        { tr: 'GÜN', en: 'DAY' },
        { tr: 'MOD', en: 'MOD' },
        { tr: 'ÜS', en: 'EXP' },
        { tr: 'VE', en: 'AND' },
        { tr: 'AY', en: 'MONTH' }
    ],

    _cachedTrToEn: null,
    _cachedEnToTr: null,

    _getTrToEnList() {
        if (!this._cachedTrToEn) {
            this._cachedTrToEn = [...this.formulaTranslations].sort((a, b) => b.tr.length - a.tr.length);
        }
        return this._cachedTrToEn;
    },

    _getEnToTrList() {
        if (!this._cachedEnToTr) {
            const map = new Map();
            this.formulaTranslations.forEach(item => {
                const enKey = item.en.toUpperCase();
                if (!map.has(enKey)) {
                    map.set(enKey, item.tr);
                }
            });
            const list = [];
            map.forEach((tr, en) => list.push({ en, tr }));
            this._cachedEnToTr = list.sort((a, b) => b.en.length - a.en.length);
        }
        return this._cachedEnToTr;
    },

    /**
     * Formül metnini hedef dile çevir
     * @param {string} formulaText - Çevrilecek formül metni (örn: "=DÜŞEYARA(A1;B1;2;YANLIŞ)")
     * @param {string} toLang - Hedef dil: 'TR' veya 'EN'
     * @returns {string} Çevrilen formül
     */
    translateFormula(formulaText, toLang) {
        if (!formulaText || typeof formulaText !== 'string') return formulaText;

        // 1. Tırnak içindeki metinleri placeholder'a alarak koru
        const stringLiterals = [];
        let cleanText = formulaText.replace(/"([^"]*(?:""[^"]*)*)"/g, (match) => {
            const placeholder = `__STR_LITERAL_${stringLiterals.length}__`;
            stringLiterals.push(match);
            return placeholder;
        });

        const targetLang = (toLang || 'TR').toUpperCase();

        if (targetLang === 'EN') {
            // TR → EN: Fonksiyon isimlerini kelime sınırları ile çevir
            this._getTrToEnList().forEach(pair => {
                const escaped = this._escapeRegex(pair.tr);
                const regex = new RegExp(`(?<![a-zA-Z0-9_ÇĞİÖŞÜçğıöşü\.])${escaped}(?![a-zA-Z0-9_ÇĞİÖŞÜçğıöşü\.])`, 'gi');
                cleanText = cleanText.replace(regex, pair.en);
            });
            // Tırnak dışındaki ayırıcıyı değiştir: ; → ,
            cleanText = cleanText.replace(/;/g, ',');
        } else {
            // EN → TR: Fonksiyon isimlerini kelime sınırları ile çevir
            this._getEnToTrList().forEach(pair => {
                const escaped = this._escapeRegex(pair.en);
                const regex = new RegExp(`(?<![a-zA-Z0-9_\.])${escaped}(?![a-zA-Z0-9_\.])`, 'gi');
                cleanText = cleanText.replace(regex, pair.tr);
            });
            // Tırnak dışındaki ayırıcıyı değiştir: , → ;
            cleanText = cleanText.replace(/,/g, ';');
        }

        // 2. Tırnak içindeki metinleri geri yükle
        stringLiterals.forEach((originalStr, idx) => {
            cleanText = cleanText.replace(`__STR_LITERAL_${idx}__`, originalStr);
        });

        return cleanText;
    },

    /**
     * Regex özel karakterlerini escape et
     */
    _escapeRegex(string) {
        return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    },

    // UI metin çevirileri
    uiTexts: {
        TR: {
            // Genel
            appTitle: 'IE-Excel Pro',
            appSubtitle: 'Endüstri Mühendisliği',
            version: 'v3.0',

            // Sidebar menü
            navWelcome: 'Ana Sayfa',
            navSimulator: 'Hücre Sabitleme ($)',
            navExcelConn: 'Excel Bağlantı & Veri',
            navVlookup: 'Düşeyara / Çaprazara',
            navLogic: 'Eğer (IF) Sihirbazı',
            navAdvLookup: 'Gelişmiş Arama & Hesaplama',
            navIeCalcs: 'IE Hesaplayıcıları',
            navDictionary: 'Formül Sözlüğü',
            navErrors: 'Hata Çözüm Kılavuzu',
            navTemplates: 'Şablon Kütüphanesi',
            navDataCleaner: 'Veri Temizleme',
            navChartAdvisor: 'Grafik Önerileri',
            navFormulaAudit: 'Formül Denetçisi',
            navParetoAbc: 'Pareto / ABC Analizi',
            navSpcCharts: 'SPC Kontrol Grafikleri',
            navCapability: 'Proses Yetenek (Cp/Cpk)',
            navErgo: 'Ergonomi Analizörü',
            capabilityHeaderTitle: 'Proses Yetenek Analizörü (Cp/Cpk)',
            capabilityHeaderDesc: 'Üretim süreçlerinin tolerans limitlerine uygunluk yeteneğini ölçün; histogram ve Normal Dağılım (Bell Curve) grafiği ile analiz edin.',
            ergoHeaderTitle: 'Ergonomik Risk Analizörü (RULA & REBA)',
            ergoHeaderDesc: 'Çalışan duruş açılarına göre ergonomik risk skorunu (RULA/REBA) hesaplayın ve düzeltici faaliyetleri belirleyin.',

            // Butonlar
            btnCopy: 'Kopyala',
            btnDownload: 'İndir',
            btnSimulate: 'Simüle Et & Görselleştir',
            btnSearch: 'Ara...',
            btnCancel: 'İptal',
            btnApply: 'Uygula',
            btnExport: 'Excel Olarak Dışa Aktar',

            // Bildirimler
            toastCopied: 'Formül panoya kopyalandı!',
            toastDownloaded: 'Excel başarıyla indirildi!',
            toastError: 'Bir hata oluştu',
            toastDesktopOnly: 'Bu özellik sadece masaüstü uygulamasında aktiftir.',

            // Arama
            searchPlaceholder: 'Formül, şablon veya hesaplayıcı ara... (Ctrl+K)',

            // Tema
            themeDark: 'Koyu Tema',
            themeLight: 'Açık Tema',

            // Dil
            formulaLang: 'Formül Dili',
            separator: 'Ayırıcı',
            separatorSemicolon: '; (Noktalı Virgül)',
            separatorComma: ', (Virgül)',

            // Welcome Page
            welcomeTitle: 'IE-Excel Pro\'ya Hoş Geldiniz',
            welcomeDesc: 'Endüstri Mühendisliği çalışmalarınız için tasarlanmış profesyonel Excel asistanı. Formülleri hızla oluşturun, IE hesaplamalarını yapın ve 35+ hazır şablonu indirin.',
            welcomeSearchBtn: 'Komut / Araç Ara (Ctrl+K)',
            welcomeTemplatesBtn: 'Şablonları Keşfet',
            welcomeTipBadge: 'GÜNÜN İPUCU',
            recentFilesTitle: 'Son Kullanılan Excel Dosyaları',
            quickLinksTitle: 'Hızlı Başlangıç',
            quickLinkSimName: 'Hücre Sabitleme Simülatörü',
            quickLinkSimDesc: 'Mutlak ve göreceli hücre referanslarını görsel olarak anlayın.',
            quickLinkConnName: 'Excel Bağlantı & Veri',
            quickLinkConnDesc: 'Excel tablolarınızı içe aktarın, verileri analiz edin.',
            quickLinkIeName: 'IE Hesaplayıcıları',
            quickLinkIeDesc: 'OEE, EOQ, PERT, Tahminleme ve Kuyruk hesaplarını yapın.',
            noRecentFiles: 'Henüz açılmış dosya yok. Excel dosya sekmesinden dosya yükleyebilirsiniz.',
            collapseMenu: 'Menüyü Daralt',
            
            // AI Translator
            navAiTranslator: 'AI Formül Sihirbazı',
            aiTitle: 'Yapay Zeka Destekli Akıllı Formül Sihirbazı',
            aiDesc: 'İstediğiniz Excel işlemini doğal dilde (Türkçe veya İngilizce) yazın, sihirbaz sizin için çalışır durumdaki Excel formülünü üretsin.',
            aiPromptHeader: 'Formül İsteğinizi Yazın',
            aiPromptPlaceholder: 'Örn: A sütunundaki verilerin kümülatif toplamını al, eğer B sütunundaki değer \'Vardiya-1\' ise topla...',
            aiSettingsBtn: 'Gemini API Ayarları',
            geminiApiKeyLabel: 'Gemini API Anahtarı:',
            apiKeyHelp: 'Gemini API anahtarınız yerel olarak cihazınızda güvenle saklanır. Herhangi bir sunucuya gönderilmez.',
            btnGenerateFormula: 'Formül Üret',
            aiOutputHeader: 'Üretilen Formül',
            generatedFormulaLabel: 'Formül (TR):',
            generatedFormulaEnLabel: 'Formula (EN):',
            formulaExplanationLabel: 'Nasıl Çalışır?',
            aiPlaceholderText: 'Henüz bir formül üretilmedi. Yapmak istediğiniz işlemi yukarıdaki alana yazıp "Formül Üret" butonuna basın.',
            aiLoadingText: 'Yapay zeka formülü analiz ediyor ve üretiyor, lütfen bekleyin...',

            // Freemium & Licensing
            paywallTitle: '⭐ Premium Özellik',
            paywallDesc: 'Tüm gelişmiş mühendislik araçlarının kilidini açın.',
            paywallFeature1: '✅ SPC Kontrol Grafikleri (X-bar R, P, C)',
            paywallFeature2: '✅ Proses Yetenek Analizi (Cp/Cpk)',
            paywallFeature3: '✅ Ergonomik Risk (RULA & REBA)',
            paywallFeature4: '✅ AI Formül Sihirbazı (Sınırsız)',
            paywallFeature5: '✅ 35+ Profesyonel Excel Şablonu',
            paywallFeature6: '✅ Pareto / ABC & Gelişmiş Arama',
            paywallPriceDesc: 'Tek Seferlik · Ömür Boyu Erişim',
            btnPaywallBuy: '🛒 Satın Al',
            btnPaywallActivate: '🔑 Lisans Anahtarım Var',
            licenseModalTitle: '🔑 Lisans Aktivasyonu',
            licenseKeyLabel: 'Lisans Anahtarınız:',
            btnActivateLicense: 'Aktive Et',
            btnDeactivateLicense: 'Lisansı Kaldır',
            btnCancelLicense: 'İptal',

            // Decision Wizard
            navDecisionWizard: 'Karar Verme Sihirbazı',
            decisionWizardTitle: 'AHP & TOPSIS Çok Kriterli Karar Verme Sihirbazı',
            decisionWizardDesc: 'Yatırım, tedarikçi veya konum seçim kararlarınızı AHP (Analitik Hiyerarşi Süreci) kriter ağırlıklandırması ve TOPSIS ideal çözüme yakınlık sıralaması ile bilimsel olarak analiz edin.',
            btnExportDecision: '📊 Excel Raporu Al',
            decisionCriteriaTitle: '1. Kriterler',
            decisionAlternativesTitle: '2. Alternatifler',
            btnCriteriaAdd: '➕ Kriter Ekle',
            btnAlternativeAdd: '➕ Alternatif Ekle',
            placeholderCriterion: 'Örn: Fiyat, Kalite, Lojistik',
            placeholderAlternative: 'Örn: Tedarikçi A, Tedarikçi B',
            ahpSectionTitle: '3. AHP Kriter Kıyaslama Matrisi (Saaty 1-9 Skalası)',
            topsisSectionTitle: '4. TOPSIS Alternatif Puan Matrisi',
            ahpConsistencyLabel: 'Tutarlılık Oranı (CR):',
            ahpConsistent: 'Karar Tutarlı',
            ahpInconsistent: 'Karar Tutarsız! Lütfen kıyaslamaları gözden geçirin.',
            directionBenefit: 'Fayda (Maksimize)',
            directionCost: 'Maliyet (Minimize)',

            // VSM Analyst
            navVsmAnalyst: 'Değer Akışı Haritalama (VSM)',
            vsmTitle: 'Yalın Üretim Değer Akışı Haritalama (VSM)',
            vsmDesc: 'Süreç adımlarınızı ve envanter bekleme noktalarını tanımlayarak Takt Süresi, Değer Katan Süre (VA), Lider Süre (PLT) ve Süreç Verimliliği (PCE) metriklerini hesaplayın; saw-tooth zaman çizgisini Canvas üzerinde analiz edin.',
            btnExportVsm: '🌿 VSM Excel Raporu Al',
            vsmTaktSettingsTitle: '1. Takt Süresi Ayarları',
            labelVsmWorkTime: 'Günlük Net Çalışma Süresi (Dakika):',
            labelVsmDemand: 'Günlük Müşteri Talebi (Adet):',
            vsmStepsTitle: '2. Süreç Akış Adımları',
            labelVsmStepType: 'Adım Tipi:',
            labelVsmStepName: 'Adım Adı:',
            labelVsmValue: 'Değer (Çevrim Süresi veya Stok Miktarı):',
            btnVsmAddStep: '➕ Adım Ekle',
            vsmPceLabel: 'Süreç Verimliliği (PCE):',
            vsmPltLabel: 'Lider Süresi (PLT):',
            vsmVaLabel: 'Katma Değerli Süre (VA):',
            vsmNvaLabel: 'Katma Değersiz Süre (NVA):',
            vsmTaktLabel: 'Takt Süresi:',
            vsmUnitSeconds: 'saniye',
            vsmUnitDays: 'gün',
            vsmUnitPieces: 'adet',
            typeProcess: 'Proses (C/T - Saniye)',
            typeInventory: 'Envanter (Stok - Adet)',
            placeholderVsmStepName: 'Örn: Talaşlı İmalat, Depo Önü',

            // Kaizen A3
            navKaizenA3: 'Kaizen A3 Problem Çözme',
            a3Title: 'Toyota Tarzı Kaizen A3 Problem Çözme Raporu',
            a3Desc: 'Kök neden analizi (5 Neden & 6M Balık Kılçığı), karşı önlemler ve 5W1H aksiyon planı ile problemleri sistematik çözün; tek sayfa A3 Excel raporu alın.',
            btnExportA3: '📋 A3 Excel Raporu Al',
            a3MetaTitle: '1. Problem Tanımı & Arka Plan',
            a3LeaderLabel: 'Lider / Ekip:',
            a3DeptLabel: 'Departman / Hat:',
            a3ProblemLabel: 'Problem İfadesi:',
            a3TargetLabel: 'Hedef & Kapsam:',
            a3FiveWhysTitle: '2. 5 Neden (5-Whys) Kök Neden Zinciri',
            a3IshikawaTitle: '3. 6M Balık Kılçığı (Ishikawa) Kök Neden Analizi',
            a3CategoryLabel: 'Kategori (6M):',
            a3CauseLabel: 'Kök Neden / Faktör:',
            btnA3AddCause: '➕ Neden Ekle',
            a3ActionTitle: '4. 5W1H Karşı Önlemler & Aksiyon Planı',
            a3ActionTask: 'Aksiyon / Ne:',
            a3ActionWho: 'Sorumlu / Kim:',
            a3ActionWhen: 'Termin / Ne Zaman:',
            btnA3AddAction: '➕ Aksiyon Ekle',
            a3StatusPending: 'Yapılacak',
            a3StatusProgress: 'Devam Ediyor',
            a3StatusDone: 'Tamamlandı',
            a3KpiCompletion: 'Aksiyon Tamamlanma:',
            a3KpiTotalActions: 'Toplam Aksiyon:',
            a3CatMan: 'İnsan (Man)',
            a3CatMachine: 'Makine (Machine)',
            a3CatMethod: 'Metot (Method)',
            a3CatMaterial: 'Malzeme (Material)',
            a3CatMeasurement: 'Ölçüm (Measurement)',
            a3CatEnvironment: 'Çevre (Environment)',

            // Carbon Footprint & Sustainability
            navCarbonFootprint: 'Karbon Ayak İzi & Sürdürülebilirlik',
            carbonTitle: 'Kurumsal Karbon Ayak İzi & Sürdürülebilirlik Analizörü',
            carbonDesc: 'GHG Protokolü standartlarında Kapsam 1 (Doğrudan), Kapsam 2 (Elektrik) ve Kapsam 3 (Dolaylı) emisyonlarınızı hesaplayın; ürün karbon ayak izini ve ağaç dengeleme ihtiyacını belirleyin.',
            btnExportCarbon: '🌱 Karbon Raporu Al (.xlsx)',
            carbonScope1Title: '1. Kapsam 1 (Doğrudan Emisyonlar)',
            carbonScope2Title: '2. Kapsam 2 (Dolaylı Elektrik Emisyonları)',
            carbonScope3Title: '3. Kapsam 3 (Değer Zinciri & Lojistik Emisyonları)',
            carbonProductionTitle: '4. Üretim & Yoğunluk Parametreleri',
            labelNaturalGas: 'Doğalgaz Tüketimi (m³):',
            labelDiesel: 'Dizel / Akaryakıt (Litre):',
            labelLpg: 'LPG Tüketimi (Litre):',
            labelElectricity: 'Şebeke Elektriği (kWh):',
            labelLogistics: 'Malzeme Taşımacılığı (ton · km):',
            labelCommute: 'Personel Ulaşım / Seyahat (km):',
            labelWaste: 'Katı Atık Miktarı (kg):',
            labelTotalProduction: 'Yıllık Toplam Üretim (Adet):',
            carbonKpiTotal: 'Toplam Karbon Emisyonu:',
            carbonKpiPerUnit: 'Birim Ürün Başına Emisyon:',
            carbonKpiTrees: 'Gerekli Ağaç Dengeleme:',
            carbonUnitTon: 'ton CO₂e',
            carbonUnitKg: 'kg CO₂e/adet',
            carbonUnitTrees: 'yetişkin ağaç/yıl',

            // Acceptance Sampling (ANSI/ASQ Z1.4)
            navAcceptanceSampling: 'Kabul Örneklemesi (ANSI Z1.4)',
            navMonteCarlo: 'Monte Carlo Simülasyonu',
            mcHeaderTitle: 'Monte Carlo Risk ve Belirsizlik Simülatörü',
            mcHeaderDesc: 'Üretim süreleri, talep dalgalanmaları ve tedarik gecikmelerini 10.000 iterasyonla simüle ederek P10/P50/P90 güven sınırlarını ve risk olasılıklarını analiz edin.',
            navLineBalancing: 'Montaj Hattı Dengeleme',
            albHeaderTitle: 'Montaj Hattı Dengeleme (Assembly Line Balancing - RPW)',
            albHeaderDesc: 'Konumsal Ağırlık Yöntemi (RPW / Helgeson-Birnie) ile görevleri istasyonlara optimize edin, öncelik ağı ve iş yükü dağılım şemaları ile denge gecikmesini minimize edin.',
            samplingTitle: 'Giriş Kalite Kontrol & Kabul Örneklemesi (ANSI/ASQ Z1.4)',
            samplingDesc: 'Parti boyutu, muayene seviyesi ve AQL parametrelerine göre örneklem hacmini (n), kabul/ret sınırlarını (Ac/Re) belirleyin ve OC eğrisi ile risk analizi yapın.',
            btnExportSampling: '📊 Kabul Örnekleme Raporu Al (.xlsx)',
            samplingSettingsTitle: '1. Muayene & Parti Parametreleri',
            labelLotSize: 'Parti / Lot Büyüklüğü (N):',
            labelInspLevel: 'Muayene Seviyesi:',
            labelAql: 'Kabul Edilebilir Kalite Seviyesi (AQL %):',
            labelPlanType: 'Muayene Planı Türü:',
            samplingKpiCode: 'Örneklem Harf Kodu:',
            samplingKpiSampleSize: 'Gereken Örnek Boyutu (n):',
            samplingKpiAcRe: 'Kabul / Ret Sınırı (Ac / Re):',
            samplingKpiProducerRisk: 'Üretici Riski (Alfa - α):',
            samplingPlanNormal: 'Normal Muayene',
            samplingPlanTightened: 'Sıkılaştırılmış Muayene',
            samplingPlanReduced: 'İndirgenmiş Muayene'
        },

        EN: {
            appTitle: 'IE-Excel Pro',
            appSubtitle: 'Industrial Engineering',
            version: 'v3.0',

            navWelcome: 'Home',
            navSimulator: 'Cell Reference ($)',
            navExcelConn: 'Excel Connect & Data',
            navVlookup: 'VLOOKUP / XLOOKUP',
            navLogic: 'IF Decision Wizard',
            navAdvLookup: 'Advanced Search & Calc',
            navIeCalcs: 'IE Calculators',
            navDictionary: 'Formula Dictionary',
            navErrors: 'Error Resolution Guide',
            navTemplates: 'Template Library',
            navDataCleaner: 'Data Cleaning',
            navChartAdvisor: 'Chart Advisor',
            navFormulaAudit: 'Formula Auditor',
            navParetoAbc: 'Pareto / ABC Analysis',
            navSpcCharts: 'SPC Control Charts',
            navCapability: 'Process Capability (Cp/Cpk)',
            navErgo: 'Ergonomic Risk Analyst',
            capabilityHeaderTitle: 'Process Capability Analyst (Cp/Cpk)',
            capabilityHeaderDesc: 'Measure compliance of production processes to tolerance limits; analyze using frequency histogram and theoretical Normal Distribution curve overlay.',
            ergoHeaderTitle: 'Ergonomic Risk Analyst (RULA & REBA)',
            ergoHeaderDesc: 'Calculate ergonomic risk score (RULA/REBA) based on body posture angles and define corrective action recommendations.',

            btnCopy: 'Copy',
            btnDownload: 'Download',
            btnSimulate: 'Simulate & Visualize',
            btnSearch: 'Search...',
            btnCancel: 'Cancel',
            btnApply: 'Apply',
            btnExport: 'Export as Excel',

            toastCopied: 'Formula copied to clipboard!',
            toastDownloaded: 'Excel downloaded successfully!',
            toastError: 'An error occurred',
            toastDesktopOnly: 'This feature is only available in the desktop app.',

            searchPlaceholder: 'Search formulas, templates, or calculators... (Ctrl+K)',

            themeDark: 'Dark Theme',
            themeLight: 'Light Theme',

            formulaLang: 'Formula Language',
            separator: 'Separator',
            separatorSemicolon: '; (Semicolon)',
            separatorComma: ', (Comma)',

            // Welcome Page
            welcomeTitle: 'Welcome to IE-Excel Pro',
            welcomeDesc: 'Professional Excel assistant designed for Industrial Engineering studies. Quickly build formulas, perform IE calculations, and download 35+ ready-made templates.',
            welcomeSearchBtn: 'Search Commands / Tools (Ctrl+K)',
            welcomeTemplatesBtn: 'Explore Templates',
            welcomeTipBadge: 'TIP OF THE DAY',
            recentFilesTitle: 'Recent Excel Files',
            quickLinksTitle: 'Quick Start',
            quickLinkSimName: 'Cell Reference Simulator',
            quickLinkSimDesc: 'Understand absolute and relative cell references visually.',
            quickLinkConnName: 'Excel Connection & Data',
            quickLinkConnDesc: 'Import your Excel spreadsheets and analyze the data.',
            quickLinkIeName: 'IE Calculators',
            quickLinkIeDesc: 'Perform OEE, EOQ, PERT, Forecasting, and Queueing calculations.',
            noRecentFiles: 'No recent files opened yet. You can import files from the Excel Connection tab.',
            collapseMenu: 'Collapse Menu',
            
            // AI Translator
            navAiTranslator: 'AI Formula Wizard',
            aiTitle: 'AI-Powered Formula Wizard',
            aiDesc: 'Describe the Excel operation you want to perform in natural language (Turkish or English), and the wizard will generate the working Excel formula.',
            aiPromptHeader: 'Write Your Formula Request',
            aiPromptPlaceholder: 'e.g. Sum values in column B if column A is greater than 100, otherwise return 0...',
            aiSettingsBtn: 'Gemini API Settings',
            geminiApiKeyLabel: 'Gemini API Key:',
            apiKeyHelp: 'Your Gemini API key is securely stored locally on your device. It is never sent to any server.',
            btnGenerateFormula: 'Generate Formula',
            aiOutputHeader: 'Generated Formula',
            generatedFormulaLabel: 'Formula (TR):',
            generatedFormulaEnLabel: 'Formula (EN):',
            formulaExplanationLabel: 'How it Works',
            aiPlaceholderText: 'No formula generated yet. Write the operation you want to perform above and click "Generate Formula".',
            aiLoadingText: 'AI is analyzing and generating the formula, please wait...',

            // Freemium & Licensing
            paywallTitle: '⭐ Premium Feature',
            paywallDesc: 'Unlock all advanced engineering tools.',
            paywallFeature1: '✅ SPC Control Charts (X-bar R, P, C)',
            paywallFeature2: '✅ Process Capability Analysis (Cp/Cpk)',
            paywallFeature3: '✅ Ergonomic Risk (RULA & REBA)',
            paywallFeature4: '✅ AI Formula Wizard (Unlimited)',
            paywallFeature5: '✅ 35+ Professional Excel Templates',
            paywallFeature6: '✅ Pareto / ABC & Advanced Search',
            paywallPriceDesc: 'One-Time Payment · Lifetime Access',
            btnPaywallBuy: '🛒 Buy Now',
            btnPaywallActivate: '🔑 I Have a License Key',
            licenseModalTitle: '🔑 License Activation',
            licenseKeyLabel: 'Your License Key:',
            btnActivateLicense: 'Activate',
            btnDeactivateLicense: 'Remove License',
            btnCancelLicense: 'Cancel',

            // Decision Wizard
            navDecisionWizard: 'Decision Wizard',
            decisionWizardTitle: 'AHP & TOPSIS Multi-Criteria Decision Wizard',
            decisionWizardDesc: 'Scientifically analyze your investment, supplier, or location selection decisions using AHP (Analytic Hierarchy Process) criteria weighting and TOPSIS similarity to ideal solution ranking.',
            btnExportDecision: '📊 Export Excel Report',
            decisionCriteriaTitle: '1. Criteria',
            decisionAlternativesTitle: '2. Alternatives',
            btnCriteriaAdd: '➕ Add Criterion',
            btnAlternativeAdd: '➕ Add Alternative',
            placeholderCriterion: 'e.g. Price, Quality, Logistics',
            placeholderAlternative: 'e.g. Supplier A, Supplier B',
            ahpSectionTitle: '3. AHP Pairwise Criteria Comparison (Saaty 1-9 Scale)',
            topsisSectionTitle: '4. TOPSIS Alternative Scoring Matrix',
            ahpConsistencyLabel: 'Consistency Ratio (CR):',
            ahpConsistent: 'Consistent Decision',
            ahpInconsistent: 'Inconsistent Decision! Please review comparisons.',
            directionBenefit: 'Benefit (Maximize)',
            directionCost: 'Cost (Minimize)',

            // VSM Analyst
            navVsmAnalyst: 'Value Stream Mapping (VSM)',
            vsmTitle: 'Lean Value Stream Mapping (VSM)',
            vsmDesc: 'Define process steps and inventory waiting points to calculate Takt Time, Value Added Time (VA), Process Lead Time (PLT), and Process Cycle Efficiency (PCE) metrics; visualize the saw-tooth time ladder on Canvas.',
            btnExportVsm: '🌿 Export VSM Excel Report',
            vsmTaktSettingsTitle: '1. Takt Time Settings',
            labelVsmWorkTime: 'Daily Net Working Time (Minutes):',
            labelVsmDemand: 'Daily Customer Demand (Pieces):',
            vsmStepsTitle: '2. Process Flow Steps',
            labelVsmStepType: 'Step Type:',
            labelVsmStepName: 'Step Name:',
            labelVsmValue: 'Value (Cycle Time or Stock Quantity):',
            btnVsmAddStep: '➕ Add Step',
            vsmPceLabel: 'Process Cycle Efficiency (PCE):',
            vsmPltLabel: 'Process Lead Time (PLT):',
            vsmVaLabel: 'Value Added Time (VA):',
            vsmNvaLabel: 'Non-Value Added Time (NVA):',
            vsmTaktLabel: 'Takt Time:',
            vsmUnitSeconds: 'seconds',
            vsmUnitDays: 'days',
            vsmUnitPieces: 'pieces',
            typeProcess: 'Process (C/T - Seconds)',
            typeInventory: 'Inventory (Stock - Pieces)',
            placeholderVsmStepName: 'e.g. Machining, Warehouse Queue',

            // Kaizen A3
            navKaizenA3: 'Kaizen A3 Problem Solving',
            a3Title: 'Toyota-Style Kaizen A3 Problem Solving Report',
            a3Desc: 'Systematically resolve issues using root cause analysis (5-Whys & 6M Fishbone), countermeasures, and 5W1H action plans; export single-page A3 Excel reports.',
            btnExportA3: '📋 Export A3 Excel Report',
            a3MetaTitle: '1. Problem Definition & Background',
            a3LeaderLabel: 'Leader / Team:',
            a3DeptLabel: 'Department / Line:',
            a3ProblemLabel: 'Problem Statement:',
            a3TargetLabel: 'Target & Scope:',
            a3FiveWhysTitle: '2. 5-Whys Root Cause Chain',
            a3IshikawaTitle: '3. 6M Fishbone (Ishikawa) Analysis',
            a3CategoryLabel: 'Category (6M):',
            a3CauseLabel: 'Root Cause / Factor:',
            btnA3AddCause: '➕ Add Cause',
            a3ActionTitle: '4. 5W1H Countermeasures & Action Plan',
            a3ActionTask: 'Action / What:',
            a3ActionWho: 'Owner / Who:',
            a3ActionWhen: 'Due Date / When:',
            btnA3AddAction: '➕ Add Action',
            a3StatusPending: 'Pending',
            a3StatusProgress: 'In Progress',
            a3StatusDone: 'Completed',
            a3KpiCompletion: 'Action Completion:',
            a3KpiTotalActions: 'Total Actions:',
            a3CatMan: 'Man',
            a3CatMachine: 'Machine',
            a3CatMethod: 'Method',
            a3CatMaterial: 'Material',
            a3CatMeasurement: 'Measurement',
            a3CatEnvironment: 'Environment',

            // Carbon Footprint & Sustainability
            navCarbonFootprint: 'Carbon Footprint & Sustainability',
            carbonTitle: 'Corporate Carbon Footprint & Sustainability Analyzer',
            carbonDesc: 'Calculate greenhouse gas emissions across Scope 1 (Direct), Scope 2 (Electricity), and Scope 3 (Supply Chain) based on GHG Protocol standards; determine product carbon footprint and required tree offsetting.',
            btnExportCarbon: '🌱 Export Carbon Report (.xlsx)',
            carbonScope1Title: '1. Scope 1 (Direct Emissions)',
            carbonScope2Title: '2. Scope 2 (Indirect Electricity Emissions)',
            carbonScope3Title: '3. Scope 3 (Supply Chain & Logistics Emissions)',
            carbonProductionTitle: '4. Production & Intensity Parameters',
            labelNaturalGas: 'Natural Gas Consumption (m³):',
            labelDiesel: 'Diesel / Fuel (Liters):',
            labelLpg: 'LPG Consumption (Liters):',
            labelElectricity: 'Grid Electricity (kWh):',
            labelLogistics: 'Freight Transport (ton · km):',
            labelCommute: 'Employee Commute (km):',
            labelWaste: 'Solid Waste (kg):',
            labelTotalProduction: 'Annual Total Production (Units):',
            carbonKpiTotal: 'Total Carbon Emission:',
            carbonKpiPerUnit: 'Emission Per Product Unit:',
            carbonKpiTrees: 'Trees Needed for Offsetting:',
            carbonUnitTon: 'ton CO₂e',
            carbonUnitKg: 'kg CO₂e/unit',
            carbonUnitTrees: 'mature trees/year',

            // Acceptance Sampling (ANSI/ASQ Z1.4)
            navAcceptanceSampling: 'Acceptance Sampling (ANSI Z1.4)',
            navMonteCarlo: 'Monte Carlo Simulation',
            mcHeaderTitle: 'Monte Carlo Risk & Uncertainty Simulator',
            mcHeaderDesc: 'Simulate production lead times, demand variations and delivery delays across 10,000 iterations to evaluate P10/P50/P90 confidence limits and risk probabilities.',
            navLineBalancing: 'Line Balancing (ALB)',
            albHeaderTitle: 'Assembly Line Balancing (RPW Algorithm)',
            albHeaderDesc: 'Optimize task-to-station assignment using Ranked Positional Weight (RPW / Helgeson-Birnie) method; minimize balance delay with precedence networks and workload charts.',
            samplingTitle: 'Incoming Quality & Acceptance Sampling (ANSI/ASQ Z1.4)',
            samplingDesc: 'Determine sample size (n) and acceptance/rejection criteria (Ac/Re) based on lot size, inspection level, and AQL; analyze risks via OC curves.',
            btnExportSampling: '📊 Export Sampling Report (.xlsx)',
            samplingSettingsTitle: '1. Inspection & Lot Parameters',
            labelLotSize: 'Lot Size (N):',
            labelInspLevel: 'Inspection Level:',
            labelAql: 'Acceptable Quality Level (AQL %):',
            labelPlanType: 'Inspection Plan Type:',
            samplingKpiCode: 'Sample Size Code Letter:',
            samplingKpiSampleSize: 'Required Sample Size (n):',
            samplingKpiAcRe: 'Accept / Reject Limits (Ac / Re):',
            samplingKpiProducerRisk: 'Producer Risk (Alpha - α):',
            samplingPlanNormal: 'Normal Inspection',
            samplingPlanTightened: 'Tightened Inspection',
            samplingPlanReduced: 'Reduced Inspection'
        }
    },

    /**
     * UI metin al
     * @param {string} key - Metin anahtarı (örn: 'appTitle')
     * @param {string} lang - Dil: 'TR' veya 'EN'
     * @returns {string} Çevrilmiş metin
     */
    getText(key, lang) {
        const texts = this.uiTexts[lang] || this.uiTexts['TR'];
        return texts[key] || key;
    }
};
