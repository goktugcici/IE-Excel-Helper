// IE-Excel Pro v2.0 — Yapay Zeka Destekli Akıllı Formül Sihirbazı Modülü
const AiTranslator = {
    init() {
        const toggleSettingsBtn = document.getElementById('btn-toggle-ai-settings');
        const saveApiKeyBtn = document.getElementById('btn-save-api-key');
        const generateBtn = document.getElementById('btn-generate-formula');
        const apiKeyInput = document.getElementById('gemini-api-key');

        if (toggleSettingsBtn) {
            toggleSettingsBtn.addEventListener('click', () => {
                const settingsPanel = document.getElementById('ai-settings-panel');
                if (settingsPanel) {
                    settingsPanel.classList.toggle('hidden');
                }
            });
        }

        if (saveApiKeyBtn && apiKeyInput) {
            // Load existing key
            const savedKey = AppState.preferences.geminiApiKey || localStorage.getItem('gemini-api-key') || '';
            apiKeyInput.value = savedKey;

            saveApiKeyBtn.addEventListener('click', async () => {
                const newKey = apiKeyInput.value.trim();
                AppState.preferences.geminiApiKey = newKey;
                localStorage.setItem('gemini-api-key', newKey);
                await AppState.savePreferences();
                Toast.success(AppState.currentLang === 'TR' ? 'API Anahtarı kaydedildi!' : 'API Key saved!');
                const settingsPanel = document.getElementById('ai-settings-panel');
                if (settingsPanel) {
                    settingsPanel.classList.add('hidden');
                }
            });
        }

        if (generateBtn) {
            generateBtn.addEventListener('click', () => {
                this.generateFormula();
            });
        }
    },

    /**
     * Kullanıcı isteğine göre formül üret
     */
    async generateFormula() {
        if (!AppState.isPremium) {
            const count = License.getDailyUsageCount('ai-translator');
            if (count >= License.DAILY_FREE_LIMIT) {
                License.showPaywall('ai-translator');
                return;
            }
        }

        const promptInput = document.getElementById('ai-prompt-input');
        if (!promptInput) return;

        const prompt = promptInput.value.trim();
        if (!prompt) {
            Toast.error(AppState.currentLang === 'TR' ? 'Lütfen yapmak istediğiniz işlemi yazın.' : 'Please enter the operation you want to perform.');
            return;
        }

        const placeholder = document.getElementById('ai-output-placeholder');
        const resultDiv = document.getElementById('ai-output-result');
        const loading = document.getElementById('ai-output-loading');
        const badge = document.getElementById('ai-engine-badge');

        if (placeholder) placeholder.classList.add('hidden');
        if (resultDiv) resultDiv.classList.add('hidden');
        if (loading) loading.classList.remove('hidden');
        if (badge) badge.classList.add('hidden');

        // 1. Try local regex parsing first
        const localResult = this.parseLocally(prompt);
        if (localResult) {
            if (loading) loading.classList.add('hidden');
            if (resultDiv) resultDiv.classList.remove('hidden');
            if (badge) {
                badge.classList.remove('hidden');
                badge.textContent = AppState.currentLang === 'TR' ? 'Yerel Motor' : 'Local Engine';
                badge.style.background = 'var(--primary-color)';
            }
            this.renderResult(localResult);
            return;
        }

        // 2. If no local match, check for API key
        const apiKey = AppState.preferences.geminiApiKey || localStorage.getItem('gemini-api-key') || '';
        if (!apiKey) {
            if (loading) loading.classList.add('hidden');
            if (placeholder) placeholder.classList.remove('hidden');
            Toast.error(AppState.currentLang === 'TR' 
                ? 'Yerel şablon eşleşmesi bulunamadı. Lütfen API Ayarlarından bir Gemini API Anahtarı girin!' 
                : 'No local template match found. Please enter a Gemini API Key in the API Settings!');
            
            // Show the API key settings panel automatically to help user
            const settingsPanel = document.getElementById('ai-settings-panel');
            if (settingsPanel) settingsPanel.classList.remove('hidden');
            return;
        }

        // 3. Generate using Gemini API
        try {
            const apiResult = await this.generateWithGemini(prompt, apiKey);
            if (loading) loading.classList.add('hidden');
            if (resultDiv) resultDiv.classList.remove('hidden');
            if (badge) {
                badge.classList.remove('hidden');
                badge.textContent = 'Gemini AI';
                badge.style.background = 'var(--accent-blue)';
            }
            this.renderResult(apiResult);
        } catch (err) {
            console.error('Gemini API Error:', err);
            if (loading) loading.classList.add('hidden');
            if (placeholder) placeholder.classList.remove('hidden');
            Toast.error(AppState.currentLang === 'TR' 
                ? 'Formül üretilirken hata oluştu: ' + err.message 
                : 'Error generating formula: ' + err.message);
        }
    },

    /**
     * Arayüzdeki sonuç alanlarını güncelle
     */
    renderResult(data) {
        const trText = document.getElementById('ai-formula-tr-text');
        const enText = document.getElementById('ai-formula-en-text');
        const expText = document.getElementById('ai-formula-explanation');

        if (trText) trText.textContent = data.formulaTr;
        if (enText) enText.textContent = data.formulaEn;
        
        if (expText) {
            expText.textContent = AppState.currentLang === 'TR' ? data.explanationTr : data.explanationEn;
        }

        // Free katmandaysa sayacı artır
        if (!AppState.isPremium) {
            License.incrementDailyUsage('ai-translator');
        }
    },

    /**
     * Yerel regex kural motoru ile basit sorguları çöz
     */
    parseLocally(prompt) {
        const text = prompt.toLowerCase().trim();

        // Helpers to match Excel ranges and cells securely (ASCII only)
        // matches A1:B10, A:A, A1, B2:D100 etc.
        const rangePattern = '([a-z]+\\d+:[a-z]+\\d+|[a-z]+:[a-z]+|[a-z]+\\d+)';
        const cellPattern = '([a-z]+\\d+)';

        // 1. EĞER / IF: "eğer A1 > 100 ise B1 yoksa C1" veya "A1 boşsa 0 yaz değilse B1"
        const ifRegex1 = new RegExp(`(?:eğer\\s+)?${cellPattern}\\s*([>=<]+)\\s*([^\\s,;]+)\\s*(?:ise|o\\s+zaman)?\\s*([^\\s,;]+)\\s*(?:değilse|yoksa|aksi\\s+takdirde)?\\s*([^\\s,;]+)?`, 'i');
        const ifRegex2 = new RegExp(`(?:eğer\\s+)?${cellPattern}\\s*(boşsa|boş\\s+ise)\\s*(?:ise|o\\s+zaman)?\\s*([^\\s,;]+)\\s*(?:değilse|yoksa|aksi\\s+takdirde)?\\s*([^\\s,;]+)?`, 'i');
        const ifRegex3 = new RegExp(`(?:eğer\\s+)?${cellPattern}\\s*(eşitse|eşittir)\\s*([^\\s,;]+)\\s*(?:ise|o\\s+zaman)?\\s*([^\\s,;]+)\\s*(?:değilse|yoksa|aksi\\s+takdirde)?\\s*([^\\s,;]+)?`, 'i');

        // Try IF (eşitse/operators/boşsa)
        if (ifRegex2.test(text)) {
            const m = text.match(ifRegex2);
            const cell = m[1].toUpperCase();
            const trueVal = m[3];
            const falseVal = m[4] || '""';
            return {
                formulaTr: `=EĞER(${cell}=""; ${trueVal.toUpperCase()}; ${falseVal.toUpperCase()})`,
                formulaEn: `=IF(${cell}="", ${trueVal.toUpperCase()}, ${falseVal.toUpperCase()})`,
                explanationTr: `Koşul Analizi (Yerel Motor):\n- Eğer ${cell} hücresi boşsa (""), ${trueVal} değerini döndürür.\n- Boş değilse ${falseVal} değerini döndürür.`,
                explanationEn: `Condition Analysis (Local Engine):\n- If cell ${cell} is empty (""), returns ${trueVal}.\n- Otherwise, returns ${falseVal}.`
            };
        }

        if (ifRegex1.test(text)) {
            const m = text.match(ifRegex1);
            const cell = m[1].toUpperCase();
            const op = m[2];
            const val = m[3];
            const trueVal = m[4];
            const falseVal = m[5] || '""';
            return {
                formulaTr: `=EĞER(${cell}${op}${val.toUpperCase()}; ${trueVal.toUpperCase()}; ${falseVal.toUpperCase()})`,
                formulaEn: `=IF(${cell}${op}${val.toUpperCase()}, ${trueVal.toUpperCase()}, ${falseVal.toUpperCase()})`,
                explanationTr: `Mantıksal Koşul (Yerel Motor):\n- Eğer ${cell} hücresi ${op} ${val} koşulunu sağlıyorsa, ${trueVal} döner.\n- Koşul sağlanmıyorsa ${falseVal} döner.`,
                explanationEn: `Logical Condition (Local Engine):\n- If cell ${cell} is ${op} ${val}, returns ${trueVal}.\n- Otherwise, returns ${falseVal}.`
            };
        }

        if (ifRegex3.test(text)) {
            const m = text.match(ifRegex3);
            const cell = m[1].toUpperCase();
            let val = m[3];
            // wrap string literals in quotes if they are not numbers
            if (isNaN(val) && !val.startsWith('"')) val = `"${val}"`;
            const trueVal = m[4];
            const falseVal = m[5] || '""';
            return {
                formulaTr: `=EĞER(${cell}=${val}; ${trueVal.toUpperCase()}; ${falseVal.toUpperCase()})`,
                formulaEn: `=IF(${cell}=${val}, ${trueVal.toUpperCase()}, ${falseVal.toUpperCase()})`,
                explanationTr: `Mantıksal Eşitlik (Yerel Motor):\n- Eğer ${cell} hücresindeki değer ${val} değerine eşitse, ${trueVal} döner.\n- Eşit değilse ${falseVal} döner.`,
                explanationEn: `Equality Check (Local Engine):\n- If cell ${cell} equals ${val}, returns ${trueVal}.\n- Otherwise, returns ${falseVal}.`
            };
        }

        // 2. DÜŞEYARA / VLOOKUP: "A1 değerini B:C aralığında ara, 2. sütunu getir"
        const vlookupRegex = new RegExp(`${cellPattern}\\s*(?:değer[a-z]*|hücre[a-z]*)?\\s*${rangePattern}\\s*(?:tablosunda|aralığında)?\\s*ara\\s*(?:ve)?\\s*(\\d+)\\.?\\s*(?:sütunu|kolonu)?\\s*(?:getir|döndür)`, 'i');
        if (vlookupRegex.test(text)) {
            const m = text.match(vlookupRegex);
            const val = m[1].toUpperCase();
            const range = m[2].toUpperCase();
            const col = m[3];
            return {
                formulaTr: `=DÜŞEYARA(${val}; ${range}; ${col}; YANLIŞ)`,
                formulaEn: `=VLOOKUP(${val}, ${range}, ${col}, FALSE)`,
                explanationTr: `Düşey Arama (Yerel Motor):\n- ${val} değerini ${range} aralığının en sol sütununda arar.\n- Değeri bulduğunda, aynı satırdaki ${col}. sütunun değerini döndürür.\n- YANLIŞ parametresi tam eşleşme yapılmasını sağlar.`,
                explanationEn: `Vertical Lookup (Local Engine):\n- Searches for ${val} in the first column of the range ${range}.\n- Returns the value in the same row from column ${col}.\n- FALSE parameter specifies that an exact match is required.`
            };
        }

        // 3. ÇAPRAZARA / XLOOKUP: "A1 değerini B:B içinde ara C:C döndür"
        const xlookupRegex = new RegExp(`${cellPattern}\\s*(?:değer[a-z]*|hücre[a-z]*)?\\s*${rangePattern}\\s*(?:içinde|sütununda)?\\s*ara\\s*(?:ve)?\\s*${rangePattern}\\s*(?:döndür|getir)`, 'i');
        if (xlookupRegex.test(text)) {
            const m = text.match(xlookupRegex);
            const val = m[1].toUpperCase();
            const searchRange = m[2].toUpperCase();
            const returnRange = m[3].toUpperCase();
            return {
                formulaTr: `=ÇAPRAZARA(${val}; ${searchRange}; ${returnRange})`,
                formulaEn: `=XLOOKUP(${val}, ${searchRange}, ${returnRange})`,
                explanationTr: `Çapraz Arama (Yerel Motor):\n- ${val} değerini ${searchRange} aralığında dikey olarak arar.\n- Eşleşen satır bulunduğunda, karşılık gelen satırdaki ${returnRange} aralığı hücresini döndürür.\n- Varsayılan olarak tam eşleşme arar.`,
                explanationEn: `Cross Lookup (Local Engine):\n- Searches for ${val} in search array ${searchRange}.\n- Returns the corresponding value from return array ${returnRange}.\n- Defaults to an exact match.`
            };
        }

        // 4. ETOPLA / SUMIF: "A:A aralığında 'cnc' olanların B:B aralığını topla"
        const sumifRegex = new RegExp(`${rangePattern}\\s*aralığında\\s*([^\\s]+)\\s*olanların\\s*${rangePattern}\\s*(?:aralığını|sütununu)?\\s*topla`, 'i');
        if (sumifRegex.test(text)) {
            const m = text.match(sumifRegex);
            const range = m[1].toUpperCase();
            let crit = m[2];
            if (isNaN(crit) && !crit.startsWith('"')) crit = `"${crit}"`;
            const sumRange = m[3].toUpperCase();
            return {
                formulaTr: `=ETOPLA(${range}; ${crit.toUpperCase()}; ${sumRange})`,
                formulaEn: `=SUMIF(${range}, ${crit.toUpperCase()}, ${sumRange})`,
                explanationTr: `Koşullu Toplama (Yerel Motor):\n- ${range} aralığındaki hücreleri kontrol eder.\n- ${crit} ölçütüne uyan satırların ${sumRange} sütunundaki karşılıklarını toplar.`,
                explanationEn: `Conditional Sum (Local Engine):\n- Checks cells in the range ${range}.\n- Sums values in ${sumRange} where the corresponding cells in ${range} match criteria ${crit}.`
            };
        }

        // 5. EĞERSAY / COUNTIF: "A:A aralığında 'Tamam' olanları say"
        const countifRegex = new RegExp(`${rangePattern}\\s*(?:sütununda|aralığında)?\\s*([^\\s]+)\\s*olanları\\s*say`, 'i');
        if (countifRegex.test(text)) {
            const m = text.match(countifRegex);
            const range = m[1].toUpperCase();
            let crit = m[2];
            if (isNaN(crit) && !crit.startsWith('"')) crit = `"${crit}"`;
            return {
                formulaTr: `=EĞERSAY(${range}; ${crit.toUpperCase()})`,
                formulaEn: `=COUNTIF(${range}, ${crit.toUpperCase()})`,
                explanationTr: `Koşullu Hücre Sayma (Yerel Motor):\n- ${range} aralığında ${crit} kriteriyle eşleşen hücrelerin sayısını bulur.`,
                explanationEn: `Conditional Cell Count (Local Engine):\n- Counts cells in the range ${range} that match criteria ${crit}.`
            };
        }

        // 6. BENZERSİZ / UNIQUE: "A1:A100 aralığındaki benzersiz değerleri listele"
        const uniqueRegex = new RegExp(`${rangePattern}\\s*(?:sütunundaki|aralığındaki)?\\s*benzersiz\\s*(?:değerleri|kayıtları)?\\s*(?:listele|getir)`, 'i');
        if (uniqueRegex.test(text)) {
            const m = text.match(uniqueRegex);
            const range = m[1].toUpperCase();
            return {
                formulaTr: `=BENZERSİZ(${range})`,
                formulaEn: `=UNIQUE(${range})`,
                explanationTr: `Benzersiz Liste (Yerel Motor):\n- ${range} aralığındaki mükerrer satırları kaldırarak tekil verilerin listesini dinamik bir dizi olarak döndürür.`,
                explanationEn: `Unique List (Local Engine):\n- Filters out duplicates in the range ${range} and returns a list of unique values as a dynamic array.`
            };
        }

        // 7. KIRP / TRIM: "A1 hücresini kırp" veya "A1 hücresinin boşluklarını temizle"
        const trimRegex = new RegExp(`${cellPattern}\\s*(?:hücre[a-z]*|veri[a-z]*|değer[a-z]*)?\\s*(?:kırp|boşluklarını\\s*temizle)`, 'i');
        if (trimRegex.test(text)) {
            const m = text.match(trimRegex);
            const cell = m[1].toUpperCase();
            return {
                formulaTr: `=KIRP(${cell})`,
                formulaEn: `=TRIM(${cell})`,
                explanationTr: `Boşluk Temizleme (Yerel Motor):\n- ${cell} hücresindeki metnin başındaki, sonundaki ve kelimeler arasındaki fazla boşlukları kaldırır.`,
                explanationEn: `Trim Spaces (Local Engine):\n- Removes leading, trailing, and double spaces within cell ${cell}.`
            };
        }

        // 8. EĞERHATA / IFERROR: "A1/B1 eğer hata verirse 0 yaz"
        const iferrorRegex = /([^\s]+)\s*(?:eğer)?\s*hata\s*verirse\s*([^\s]+)\s*(?:yaz|döndür)/i;
        if (iferrorRegex.test(text)) {
            const m = text.match(iferrorRegex);
            const formula = m[1];
            const fallback = m[2];
            return {
                formulaTr: `=EĞERHATA(${formula.toUpperCase()}; ${fallback.toUpperCase()})`,
                formulaEn: `=IFERROR(${formula.toUpperCase()}, ${fallback.toUpperCase()})`,
                explanationTr: `Hata Yönetimi (Yerel Motor):\n- ${formula} işleminin sonucunu hesaplar.\n- Sonuç hata verirse (#YOK, #SAYI/0!, #DEĞER! vb.) bunun yerine ${fallback} değerini döndürür.`,
                explanationEn: `Error Catching (Local Engine):\n- Computes the formula ${formula}.\n- If it results in an error (#N/A, #DIV/0!, #VALUE! etc.), returns ${fallback} instead.`
            };
        }

        return null;
    },

    /**
     * Gemini API'ye istek göndererek formül üret
     */
    async generateWithGemini(prompt, apiKey) {
        const systemPrompt = `Excel formülü üretme uzmanı bir yapay zekasın. Kullanıcıların doğal dil isteklerini Excel formülüne dönüştürmelisin.
Aşağıdaki kurallara kesinlikle uy:
1. Yanıtı SADECE ve SADECE JSON formatında döndür. Yanıtın içine markdown kod bloğu (\`\`\`json veya \`\`\`) veya açıklama metni ekleme. Sadece geçerli bir JSON string döndür.
2. JSON nesnesi şu alanları içermelidir:
   - "formulaTr": Türkçe Excel formülü. Noktalı virgül (;) parametre ayıracı kullanmalı (örn: =EĞER(A1>10; B1; C1)). Türkçe fonksiyon isimleri kullanmalı (DÜŞEYARA, ÇAPRAZARA, EĞER vb.).
   - "formulaEn": İngilizce Excel formülü. Virgül (,) parametre ayıracı kullanmalı (örn: =IF(A1>10, B1, C1)). İngilizce fonksiyon isimleri kullanmalı (VLOOKUP, XLOOKUP, IF vb.).
   - "explanationTr": Formülün Türkçe adım adım açıklaması.
   - "explanationEn": Formülün İngilizce adım adım açıklaması.
   - "confidence": 0.0 ile 1.0 arasında bir güven skoru.
3. Formülleri yazarken en uygun, en modern ve en temiz yöntemi seç (varsa XLOOKUP / ÇAPRAZARA tercih et).`;

        const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent';
        const response = await fetch(url, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'x-goog-api-key': apiKey
            },
            body: JSON.stringify({
                contents: [{
                    parts: [{
                        text: `${systemPrompt}\n\nKullanıcı İsteği: "${prompt}"`
                    }]
                }]
            })
        });

        if (!response.ok) {
            const errData = await response.json().catch(() => ({}));
            throw new Error(errData.error?.message || `HTTP ${response.status}`);
        }

        const data = await response.json();
        if (!data.candidates || data.candidates.length === 0) {
            throw new Error('Gemini API returned no candidates.');
        }

        let text = data.candidates[0].content.parts[0].text.trim();
        
        // Strip markdown formatting if Gemini ignored the instruction
        if (text.startsWith('```json')) {
            text = text.substring(7, text.length - 3).trim();
        } else if (text.startsWith('```')) {
            text = text.substring(3, text.length - 3).trim();
        }

        try {
            return JSON.parse(text);
        } catch (e) {
            console.error('Failed to parse Gemini response as JSON. Raw text was:', text);
            // Fallback: if it's not a valid JSON, try to extract formula directly
            return {
                formulaTr: text,
                formulaEn: text,
                explanationTr: 'Yapay zeka yanıtı parse edilemedi: ' + text,
                explanationEn: 'Could not parse AI response: ' + text
            };
        }
    }
};
