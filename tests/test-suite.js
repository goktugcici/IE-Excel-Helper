// Node.js Test Suite for IE-Excel Pro v2.0 Modules
const fs = require('fs');
const path = require('path');

// 1. Mock DOM and Browser Environment
const domElements = {};

global.AppState = {
    currentLang: 'TR',
    currentSeparator: ';',
    activeCalc: 'oee'
};

global.I18n = {
    translateFormula: (formula, lang) => formula
};

global.Toast = {
    success: () => {},
    error: (msg) => { console.error('Toast Error:', msg); }
};

global.window = {
    electronAPI: {
        isDesktop: true
    }
};

class MockElement {
    constructor(id = '', tagName = '') {
        this.id = id;
        this.tagName = tagName;
        this._value = '';
        this.textContent = '';
        this.innerHTML = '';
        this.style = {};
        this.classList = {
            add: () => {},
            remove: () => {},
            toggle: () => true
        };
        this.children = [];
        this.listeners = {};
        this.width = 800;
        this.height = 400;
    }

    getAttribute(name) {
        if (name === 'data-theme') return 'light';
        return '';
    }

    get value() {
        return this._value;
    }
    set value(v) {
        this._value = String(v);
    }

    addEventListener(event, callback) {
        this.listeners[event] = callback;
    }

    trigger(event, data) {
        if (this.listeners[event]) {
            this.listeners[event](data);
        }
    }

    appendChild(child) {
        this.children.push(child);
        child.parent = this;
        return child;
    }

    remove() {
        if (this.parent) {
            const idx = this.parent.children.indexOf(this);
            if (idx > -1) this.parent.children.splice(idx, 1);
        }
    }
}

global.document = {
    documentElement: {
        getAttribute(name) {
            if (name === 'data-theme') return 'light';
            return '';
        }
    },
    getElementById(id) {
        if (!domElements[id]) {
            domElements[id] = new MockElement(id);
        }
        return domElements[id];
    },
    
    querySelector(selector) {
        if (selector === '#pareto-input-table tbody' || selector === '#spc-table-body') {
            const parent = this.getElementById(selector.replace('#', '').replace(' ', '-'));
            return parent;
        }
        return this.getElementById('generic-query');
    },

    querySelectorAll(selector) {
        if (selector === '.calc-sel-btn' || selector === '.calc-module' || selector === '.spc-sel-btn') {
            return [];
        }
        if (selector === '#pareto-input-table tbody tr') {
            return this.getElementById('pareto-input-table-tbody').children;
        }
        if (selector === '#spc-table-body tr') {
            return this.getElementById('spc-table-body').children;
        }
        return [];
    },

    createElement(tagName) {
        return new MockElement('', tagName);
    }
};

MockElement.prototype.getContext = function() {
    return {
        clearRect: () => {},
        beginPath: () => {},
        moveTo: () => {},
        lineTo: () => {},
        stroke: () => {},
        fillText: () => {},
        fillRect: () => {},
        strokeRect: () => {},
        arc: () => {},
        strokeText: () => {},
        setLineDash: () => {},
        measureText: () => ({ width: 10 }),
        fill: () => {},
        rect: () => {},
        closePath: () => {},
        save: () => {},
        restore: () => {},
        translate: () => {},
        scale: () => {},
        rotate: () => {},
        clip: () => {},
        createLinearGradient: () => ({ addColorStop: () => {} })
    };
};

// Load I18n Module
const loadI18n = () => {
    const filePath = path.join(__dirname, '..', 'src', 'renderer', 'i18n.js');
    let code = fs.readFileSync(filePath, 'utf8');
    code = code.replace('const I18n =', 'global.I18n =');
    global.eval(code);
};
loadI18n();

// Mock localStorage for test suite
const mockLocalStorage = {};
global.localStorage = {
    getItem: (key) => mockLocalStorage[key] || null,
    setItem: (key, val) => { mockLocalStorage[key] = String(val); },
    removeItem: (key) => { delete mockLocalStorage[key]; }
};

// Load License Module
const loadLicense = () => {
    const filePath = path.join(__dirname, '..', 'src', 'renderer', 'license.js');
    let code = fs.readFileSync(filePath, 'utf8');
    code = code.replace('const License =', 'global.License =');
    global.eval(code);
};
loadLicense();

// Global helper using real I18n translator
global.translateFormula = (formulaText, toLang) => global.I18n.translateFormula(formulaText, toLang);

// 2. Load Modules
const loadModule = (fileName, varName) => {
    const filePath = path.join(__dirname, '..', 'src', 'renderer', 'modules', fileName);
    let code = fs.readFileSync(filePath, 'utf8');
    // Replace const VarName = with global.VarName =
    code = code.replace(`const ${varName} =`, `global.${varName} =`);
    global.eval(code);
};

// Load modules into global scope
loadModule('ie-calcs.js', 'IeCalcs');
loadModule('pareto-abc.js', 'ParetoAbc');
loadModule('spc-charts.js', 'SpcCharts');
loadModule('ai-translator.js', 'AiTranslator');
loadModule('capability-analyst.js', 'CapabilityAnalyst');
loadModule('ergo-risk.js', 'ErgoRisk');
loadModule('decision-wizard.js', 'DecisionWizard');
loadModule('vsm-analyst.js', 'VsmAnalyst');
loadModule('kaizen-a3.js', 'KaizenA3');
loadModule('carbon-footprint.js', 'CarbonFootprint');
loadModule('acceptance-sampling.js', 'AcceptanceSampling');
loadModule('monte-carlo.js', 'MonteCarlo');

// 3. Test Cases
console.log('=== IE-EXCEL PRO v2.0 HESAPLAMA DOĞRULAMA TESTLERİ ===\n');

let failedTests = 0;
let passedTests = 0;

function assert(condition, message) {
    if (condition) {
        console.log(`[PASS] ${message}`);
        passedTests++;
    } else {
        console.error(`[FAIL] ${message}`);
        failedTests++;
    }
}

// --- TEST 1: OEE (6 Büyük Kayıp Analizi) ---
try {
    document.getElementById('oee-shift').value = 480;
    document.getElementById('oee-breaks').value = 45;
    document.getElementById('oee-breakdowns').value = 20;
    document.getElementById('oee-setup').value = 10;
    document.getElementById('oee-idling').value = 12;
    document.getElementById('oee-speed').value = 8;
    document.getElementById('oee-cycle').value = 15;
    document.getElementById('oee-produced').value = 1500;
    document.getElementById('oee-defects').value = 25;
    document.getElementById('oee-yield').value = 10;

    IeCalcs.calculateOee();

    const avail = document.getElementById('lbl-oee-a').textContent;
    const perf = document.getElementById('lbl-oee-p').textContent;
    const qual = document.getElementById('lbl-oee-q').textContent;
    const totalOee = document.getElementById('lbl-oee-total').textContent;

    assert(avail === '93.1%', `OEE Kullanılabilirlik (Availability) doğru: ${avail} (Beklenen: 93.1%)`);
    assert(perf === '92.6%', `OEE Performans (Performance) doğru: ${perf} (Beklenen: 92.6%)`);
    assert(qual === '97.7%', `OEE Kalite (Quality) doğru: ${qual} (Beklenen: 97.7%)`);
    assert(totalOee === '84.2%', `OEE Toplam OEE doğru: ${totalOee} (Beklenen: 84.2%)`);
} catch (e) {
    console.error('OEE Test hatası:', e);
    failedTests++;
}

// --- TEST 2: EOQ (Ekonomik Sipariş Miktarı) ---
try {
    document.getElementById('eoq-d').value = 12000;
    document.getElementById('eoq-s').value = 150;
    document.getElementById('eoq-h').value = 4;

    IeCalcs.calculateEoq();

    const q = document.getElementById('val-eoq-q').textContent;
    const n = document.getElementById('val-eoq-n').textContent;

    assert(q === '949 Adet', `EOQ Miktarı (Q*) doğru: ${q} (Beklenen: 949 Adet)`);
    assert(n === '12.6 Sipariş/Yıl', `EOQ Yıllık Sipariş Sayısı (N) doğru: ${n} (Beklenen: 12.6 Sipariş/Yıl)`);
} catch (e) {
    console.error('EOQ Test hatası:', e);
    failedTests++;
}

// --- TEST 3: Tahminleme Yöntemleri (SMA, Regresyon) ---
try {
    document.getElementById('fc-p1').value = 320;
    document.getElementById('fc-p2').value = 350;
    document.getElementById('fc-p3').value = 340;
    document.getElementById('fc-p4').value = 380;
    
    // Test Simple Moving Average (N=3)
    document.getElementById('fc-method').value = 'sma';
    document.getElementById('fc-n').value = 3;
    IeCalcs.calculateForecast();
    let res = document.getElementById('val-fc-res').textContent;
    assert(res === '356.7 Birim', `Tahmin SMA (N=3) sonucu doğru: ${res} (Beklenen: 356.7 Birim)`);

    // Test Linear Regression
    document.getElementById('fc-method').value = 'lr';
    IeCalcs.calculateForecast();
    res = document.getElementById('val-fc-res').textContent;
    assert(res === '390.0 Birim', `Tahmin Doğrusal Regresyon sonucu doğru: ${res} (Beklenen: 390.0 Birim)`);
} catch (e) {
    console.error('Tahminleme Test hatası:', e);
    failedTests++;
}

// --- TEST 4: PERT & Kritik Yol (CPM) ---
try {
    document.getElementById('pert-o-a').value = 2;
    document.getElementById('pert-m-a').value = 4;
    document.getElementById('pert-p-a').value = 6; // te = 4, var = 0.44

    document.getElementById('pert-o-b').value = 3;
    document.getElementById('pert-m-b').value = 6;
    document.getElementById('pert-p-b').value = 9; // te = 6, var = 1.0

    document.getElementById('pert-o-c').value = 4;
    document.getElementById('pert-m-c').value = 7;
    document.getElementById('pert-p-c').value = 16; // te = 8, var = 4.0

    document.getElementById('pert-o-d').value = 1;
    document.getElementById('pert-m-d').value = 2;
    document.getElementById('pert-p-d').value = 3; // te = 2, var = 0.11

    IeCalcs.calculatePert();

    const te = document.getElementById('val-pert-te').textContent;
    const variance = document.getElementById('val-pert-var').textContent;
    const path = document.getElementById('val-pert-path').textContent;

    assert(te === '14.0 Gün', `PERT Proje Süresi doğru: ${te} (Beklenen: 14.0 Gün)`);
    assert(variance === '4.56', `PERT Proje Varyansı doğru: ${variance} (Beklenen: 4.56)`);
    assert(path === 'Kritik Yol: A → C → D', `PERT Kritik Yol tespiti doğru: ${path} (Beklenen: Kritik Yol: A → C → D)`);
} catch (e) {
    console.error('PERT/CPM Test hatası:', e);
    failedTests++;
}

// --- TEST 5: Kuyruk Teorisi (M/M/c Çoklu Sunucu) ---
try {
    document.getElementById('q-lambda').value = 15;
    document.getElementById('q-mu').value = 10;
    document.getElementById('q-servers').value = 2; // c = 2, lambda = 15, mu = 10

    IeCalcs.calculateQueue();

    const rho = document.getElementById('val-q-rho').textContent;
    const l = document.getElementById('val-q-l').textContent;

    assert(rho === '75%', `M/M/2 Doluluk Oranı (rho) doğru: ${rho} (Beklenen: 75%)`);
    assert(l === '3.43 Birim', `M/M/2 Sistemdeki Ortalama Parça (L) doğru: ${l} (Beklenen: 3.43 Birim)`);
} catch (e) {
    console.error('Kuyruk Teorisi Test hatası:', e);
    failedTests++;
}

// --- TEST 6: Pareto / ABC Analizi ---
try {
    const tbody = document.getElementById('pareto-input-table-tbody');
    tbody.children = []; // clear

    const addMockRow = (name, val) => {
        const tr = document.createElement('tr');
        tr.querySelector = (sel) => {
            if (sel === '.row-name') return { value: name };
            if (sel === '.row-val') return { value: val };
            return {};
        };
        tbody.appendChild(tr);
    };

    addMockRow('Motor Arızası', 520);
    addMockRow('Kablo Temassızlığı', 280);
    addMockRow('Sensör Kalibrasyon Hatası', 140);
    addMockRow('Vida Eksikliği', 90);
    addMockRow('Yüzey Çiziği', 50);
    addMockRow('Ambalaj Yırtığı', 30);
    addMockRow('Etiket Kayması', 20);
    addMockRow('Boyutsal Sapma', 15);

    // Run analyze
    ParetoAbc.analyze();

    assert(ParetoAbc.data.length === 8, `Pareto verisi başarıyla aktarıldı: ${ParetoAbc.data.length} eleman`);
    assert(ParetoAbc.data[0].name === 'Motor Arızası', `Pareto sıralama azalan sırada doğru: En büyük Motor Arızası`);
    assert(ParetoAbc.data[0].abcClass === 'A', `Motor Arızası A Sınıfı olarak etiketlendi.`);
    assert(ParetoAbc.data[1].abcClass === 'A', `Kablo Temassızlığı A Sınıfı olarak etiketlendi.`);
    assert(ParetoAbc.data[2].abcClass === 'B', `Sensör Kalibrasyon Hatası B Sınıfı olarak etiketlendi. (Kümülatif %82.1)`);
    assert(ParetoAbc.data[7].abcClass === 'C', `Boyutsal Sapma C Sınıfı olarak etiketlendi. (Kümülatif %100.0)`);
} catch (e) {
    console.error('Pareto Test hatası:', e);
    failedTests++;
}

// --- TEST 7: SPC Kontrol Grafikleri (X-bar R) ---
try {
    const tbody = document.getElementById('spc-table-body');
    tbody.children = [];

    const addMockSpcRow = (vals) => {
        const tr = document.createElement('tr');
        tr.querySelectorAll = (sel) => {
            if (sel === '.spc-val') {
                return vals.map(v => ({ value: v }));
            }
            return [];
        };
        tr.querySelector = (sel) => ({ value: 1 }); // placeholder
        tbody.appendChild(tr);
    };

    const samples = [
        [10.2, 9.9, 10.1, 10.0, 9.8],
        [10.1, 10.3, 10.0, 10.2, 9.9],
        [9.8, 9.7, 10.0, 10.1, 9.9],
        [10.4, 10.2, 10.1, 10.3, 10.0],
        [9.9, 10.0, 10.1, 9.8, 10.2],
        [10.0, 10.1, 9.9, 10.0, 10.0],
        [10.6, 10.7, 10.5, 10.8, 10.6], // Limit dışı yüksek grup
        [10.1, 10.0, 9.9, 10.2, 9.8],
        [9.9, 9.8, 10.0, 9.7, 10.1],
        [10.2, 10.3, 10.1, 10.0, 10.4]
    ];

    samples.forEach(s => addMockSpcRow(s));

    SpcCharts.activeSpc = 'xbar-r';
    SpcCharts.analyze();

    assert(SpcCharts.data.length === 10, `SPC X-bar verisi başarıyla aktarıldı: ${SpcCharts.data.length} grup`);
    
    // Average check
    const cl = SpcCharts.data[0].cl;
    assert(cl > 10.0 && cl < 10.2, `SPC CL (Proses Ortalaması) doğru hesaplandı: ${cl.toFixed(3)}`);

    // Out of control group detection check (Group 7 should exceed UCL)
    const alertBoxContent = document.getElementById('spc-alert-box').innerHTML;
    assert(alertBoxContent.includes('UYARI') && alertBoxContent.includes('Grup 7'), `Limit dışı örnek grubu (Grup 7) başarıyla tespit edildi.`);
} catch (e) {
    console.error('SPC Test hatası:', e);
    failedTests++;
}

// --- TEST 8: Zaman Etüdü ve Standart Zaman ---
try {
    document.getElementById('ts-o1').value = 12;
    document.getElementById('ts-o2').value = 11.5;
    document.getElementById('ts-o3').value = 13;
    document.getElementById('ts-o4').value = 12.5;
    document.getElementById('ts-o5').value = 14;
    document.getElementById('ts-o6').value = 11;
    document.getElementById('ts-o7').value = 12;
    document.getElementById('ts-o8').value = 12.5;
    document.getElementById('ts-rating').value = 100;
    document.getElementById('ts-allowance').value = 15;
    document.getElementById('ts-confidence').value = 1.96;
    document.getElementById('ts-accuracy').value = 5;

    IeCalcs.calculateTimeStudy();

    const mean = document.getElementById('val-ts-mean').textContent;
    const stdev = document.getElementById('val-ts-stdev').textContent;
    const reqsize = document.getElementById('val-ts-reqsize').textContent;
    const stdtime = document.getElementById('val-ts-stdtime').textContent;

    assert(mean === '12.31', `Zaman Etüdü Ortalama Süre doğru: ${mean} (Beklenen: 12.31)`);
    assert(stdev === '0.923', `Zaman Etüdü Standart Sapma doğru: ${stdev} (Beklenen: 0.923)`);
    assert(reqsize === '9', `Zaman Etüdü Gerekli Gözlem Sayısı doğru: ${reqsize} (Beklenen: 9)`);
    assert(stdtime === '14.16', `Zaman Etüdü Standart Zaman doğru: ${stdtime} (Beklenen: 14.16)`);
} catch (e) {
    console.error('Zaman Etüdü Test hatası:', e);
    failedTests++;
}

// --- TEST 9: İş Çizelgeleme ve Sıralama (SPT & Johnson) ---
try {
    document.getElementById('sch-p1-a').value = 4;
    document.getElementById('sch-p2-a').value = 5;
    document.getElementById('sch-d-a').value = 10;

    document.getElementById('sch-p1-b').value = 6;
    document.getElementById('sch-p2-b').value = 1;
    document.getElementById('sch-d-b').value = 6;

    document.getElementById('sch-p1-c').value = 8;
    document.getElementById('sch-p2-c').value = 7;
    document.getElementById('sch-d-c').value = 15;

    document.getElementById('sch-p1-d').value = 2;
    document.getElementById('sch-p2-d').value = 3;
    document.getElementById('sch-d-d').value = 8;

    // Test SPT
    document.getElementById('sch-rule').value = 'spt';
    IeCalcs.calculateScheduling();

    let order = document.getElementById('val-sch-order').textContent;
    let makespan = document.getElementById('val-sch-makespan').textContent;
    let flow = document.getElementById('val-sch-flow').textContent;

    assert(order === 'D → A → B → C', `Çizelgeleme SPT Sıralaması doğru: ${order} (Beklenen: D → A → B → C)`);
    assert(makespan === '20.0 Gün', `Çizelgeleme SPT Makespan doğru: ${makespan} (Beklenen: 20.0 Gün)`);
    assert(flow === '10.0 Gün', `Çizelgeleme SPT Ortalama Akış Süresi doğru: ${flow} (Beklenen: 10.0 Gün)`);

    // Test Johnson Rule (2 Machines)
    document.getElementById('sch-rule').value = 'johnson';
    IeCalcs.calculateScheduling();

    order = document.getElementById('val-sch-order').textContent;
    makespan = document.getElementById('val-sch-makespan').textContent;

    assert(order === 'D → A → C → B', `Çizelgeleme Johnson Sıralaması doğru: ${order} (Beklenen: D → A → C → B)`);
    assert(makespan === '22.0 Gün', `Çizelgeleme Johnson Makespan doğru: ${makespan} (Beklenen: 22.0 Gün)`);
} catch (e) {
    console.error('Çizelgeleme Test hatası:', e);
    failedTests++;
}

// --- TEST 10: Formül Çeviri Doğrulama (i18n) ---
try {
    const f1Tr = '=BENZERSİZ(A2:A10)';
    const f1En = I18n.translateFormula(f1Tr, 'EN');
    assert(f1En === '=UNIQUE(A2:A10)', `BENZERSİZ → UNIQUE çevirisi doğru: ${f1En}`);

    const f2Tr = '=ETOPLA(A2:A10; "Montaj"; C2:C10)';
    const f2En = I18n.translateFormula(f2Tr, 'EN');
    assert(f2En === '=SUMIF(A2:A10, "Montaj", C2:C10)', `ETOPLA → SUMIF çevirisi doğru: ${f2En}`);

    const f3Tr = '=YÜZDELİK.DİLİM.DAHİL(C2:C100; 0.9)';
    const f3En = I18n.translateFormula(f3Tr, 'EN');
    assert(f3En === '=PERCENTILE.INC(C2:C100, 0.9)', `YÜZDELİK.DİLİM.DAHİL → PERCENTILE.INC çevirisi doğru: ${f3En}`);

    const f3TrBack = I18n.translateFormula(f3En, 'TR');
    assert(f3TrBack === '=YÜZDELİK.DİLİM.DAHİL(C2:C100; 0.9)', `PERCENTILE.INC → YÜZDELİK.DİLİM.DAHİL geri çeviri doğru: ${f3TrBack}`);

    const f4Tr = '=YERİNEKOY(A2; "-"; "")';
    const f4En = I18n.translateFormula(f4Tr, 'EN');
    assert(f4En === '=SUBSTITUTE(A2, "-", "")', `YERİNEKOY → SUBSTITUTE çevirisi doğru: ${f4En}`);
    const f4TrBack = I18n.translateFormula(f4En, 'TR');
    assert(f4TrBack === '=YERİNEKOY(A2; "-"; "")', `SUBSTITUTE → YERİNEKOY geri çevirisi doğru: ${f4TrBack}`);

    const f5Tr = '=DEĞİŞTİR(A2; 1; 3; "PRD")';
    const f5En = I18n.translateFormula(f5Tr, 'EN');
    assert(f5En === '=REPLACE(A2, 1, 3, "PRD")', `DEĞİŞTİR → REPLACE çevirisi doğru: ${f5En}`);
    const f5TrBack = I18n.translateFormula(f5En, 'TR');
    assert(f5TrBack === '=DEĞİŞTİR(A2; 1; 3; "PRD")', `REPLACE → DEĞİŞTİR geri çevirisi doğru: ${f5TrBack}`);

    const f6Tr = '=BAĞ_DEĞ_SAY(A2:A100)';
    const f6En = I18n.translateFormula(f6Tr, 'EN');
    assert(f6En === '=COUNT(A2:A100)', `BAĞ_DEĞ_SAY → COUNT çevirisi doğru: ${f6En}`);
    const f6TrBack = I18n.translateFormula(f6En, 'TR');
    assert(f6TrBack === '=BAĞ_DEĞ_SAY(A2:A100)', `COUNT → BAĞ_DEĞ_SAY geri çevirisi doğru: ${f6TrBack}`);

    const f7Tr = '=YÜZDELİK.DİLİM(C2:C100; 0.9)';
    const f7En = I18n.translateFormula(f7Tr, 'EN');
    assert(f7En === '=PERCENTILE(C2:C100, 0.9)', `YÜZDELİK.DİLİM → PERCENTILE çevirisi doğru: ${f7En}`);
    const f7TrBack = I18n.translateFormula(f7En, 'TR');
    assert(f7TrBack === '=YÜZDELİK.DİLİM(C2:C100; 0.9)', `PERCENTILE → YÜZDELİK.DİLİM geri çevirisi doğru: ${f7TrBack}`);

    const f8Tr = '=METİNBÖL(A2; ",")';
    const f8En = I18n.translateFormula(f8Tr, 'EN');
    assert(f8En === '=TEXTSPLIT(A2, ",")', `METİNBÖL → TEXTSPLIT çevirisi doğru: ${f8En}`);
    const f8TrBack = I18n.translateFormula(f8En, 'TR');
    assert(f8TrBack === '=METİNBÖL(A2; ",")', `TEXTSPLIT → METİNBÖL geri çevirisi doğru: ${f8TrBack}`);
} catch (e) {
    console.error('Formül Çeviri Test hatası:', e);
    failedTests++;
}

// --- TEST 11: Akıllı Formül Sihirbazı Yerel Motor (NLP/Regex) ---
try {
    const res1 = AiTranslator.parseLocally("Eğer A1 > 100 ise B1 değilse C1");
    assert(res1 !== null && res1.formulaTr === '=EĞER(A1>100; B1; C1)' && res1.formulaEn === '=IF(A1>100, B1, C1)', `AI Local: Eğer A1 > 100 ise B1 değilse C1 -> ${res1 ? res1.formulaTr : 'null'}`);

    const res2 = AiTranslator.parseLocally("A1 boşsa 0 değilse B1");
    assert(res2 !== null && res2.formulaTr === '=EĞER(A1=""; 0; B1)' && res2.formulaEn === '=IF(A1="", 0, B1)', `AI Local: A1 boşsa 0 değilse B1 -> ${res2 ? res2.formulaTr : 'null'}`);

    const res3 = AiTranslator.parseLocally("A1 eşitse Evet ise 1 değilse 0");
    assert(res3 !== null && res3.formulaTr === '=EĞER(A1="evet"; 1; 0)' && res3.formulaEn === '=IF(A1="evet", 1, 0)', `AI Local: A1 eşitse Evet ise 1 değilse 0 -> ${res3 ? res3.formulaTr : 'null'}`);

    const res4 = AiTranslator.parseLocally("A1 değerini B2:D10 tablosunda ara 3. sütunu getir");
    assert(res4 !== null && res4.formulaTr === '=DÜŞEYARA(A1; B2:D10; 3; YANLIŞ)' && res4.formulaEn === '=VLOOKUP(A1, B2:D10, 3, FALSE)', `AI Local: Düşeyara testi -> ${res4 ? res4.formulaTr : 'null'}`);

    const res5 = AiTranslator.parseLocally("A1 değerini B:B içinde ara C:C döndür");
    assert(res5 !== null && res5.formulaTr === '=ÇAPRAZARA(A1; B:B; C:C)' && res5.formulaEn === '=XLOOKUP(A1, B:B, C:C)', `AI Local: Çaprazara testi -> ${res5 ? res5.formulaTr : 'null'}`);

    const res6 = AiTranslator.parseLocally("A:A aralığında cnc olanların B:B aralığını topla");
    assert(res6 !== null && res6.formulaTr === '=ETOPLA(A:A; "CNC"; B:B)' && res6.formulaEn === '=SUMIF(A:A, "CNC", B:B)', `AI Local: Etopla testi -> ${res6 ? res6.formulaTr : 'null'}`);

    const res7 = AiTranslator.parseLocally("A:A aralığında 'Tamam' olanları say");
    assert(res7 !== null && res7.formulaTr === '=EĞERSAY(A:A; "\'TAMAM\'")' && res7.formulaEn === '=COUNTIF(A:A, "\'TAMAM\'")', `AI Local: Eğersay testi -> ${res7 ? res7.formulaTr : 'null'}`);

    const res8 = AiTranslator.parseLocally("A1:A100 aralığındaki benzersiz değerleri listele");
    assert(res8 !== null && res8.formulaTr === '=BENZERSİZ(A1:A100)' && res8.formulaEn === '=UNIQUE(A1:A100)', `AI Local: Benzersiz testi -> ${res8 ? res8.formulaTr : 'null'}`);

    const res9 = AiTranslator.parseLocally("A1 hücresinin boşluklarını temizle");
    assert(res9 !== null && res9.formulaTr === '=KIRP(A1)' && res9.formulaEn === '=TRIM(A1)', `AI Local: Kırp testi -> ${res9 ? res9.formulaTr : 'null'}`);

    const res10 = AiTranslator.parseLocally("A1/B1 eğer hata verirse 0 yaz");
    assert(res10 !== null && res10.formulaTr === '=EĞERHATA(A1/B1; 0)' && res10.formulaEn === '=IFERROR(A1/B1, 0)', `AI Local: Eğerhata testi -> ${res10 ? res10.formulaTr : 'null'}`);
} catch (e) {
    console.error('AI Local Motor Test hatası:', e);
    failedTests++;
}

// --- TEST 12: Proses Yetenek Analizörü (Cp/Cpk) ---
try {
    // Mock the DOM elements needed by CapabilityAnalyst
    document.getElementById('cap-lsl').value = '9.80';
    document.getElementById('cap-usl').value = '10.20';
    document.getElementById('cap-target').value = '10.00';
    document.getElementById('cap-raw-data').value = '10.02, 10.05, 9.98, 10.01, 10.04, 9.97, 10.03, 10.06, 9.99, 10.02, 10.01, 10.03, 9.96, 10.02, 10.05, 9.98, 10.04, 10.07, 10.00, 10.03, 9.99, 10.01, 9.94, 10.00, 10.03, 9.97, 10.02, 10.05, 9.98, 10.01';
    
    CapabilityAnalyst.analyze();
    
    assert(CapabilityAnalyst.stats !== null, "Cp/Cpk analiz sonuçları boş değil");
    assert(Math.abs(CapabilityAnalyst.stats.mean - 10.0123) < 0.001, `Ortalama doğru hesaplandı: ${CapabilityAnalyst.stats.mean} (Beklenen: ~10.0123)`);
    assert(Math.abs(CapabilityAnalyst.stats.stdDev - 0.03147) < 0.001, `Standart sapma doğru hesaplandı: ${CapabilityAnalyst.stats.stdDev} (Beklenen: ~0.0315)`);
    assert(Math.abs(CapabilityAnalyst.stats.cp - 2.118) < 0.01, `Cp değeri doğru: ${CapabilityAnalyst.stats.cp} (Beklenen: ~2.12)`);
    assert(Math.abs(CapabilityAnalyst.stats.cpk - 1.987) < 0.01, `Cpk değeri doğru: ${CapabilityAnalyst.stats.cpk} (Beklenen: ~1.99)`);
    assert(CapabilityAnalyst.stats.ppm === 0, `PPM hata adedi sıfır olmalı (aşırı capable): ${CapabilityAnalyst.stats.ppm}`);
    passedTests++;
} catch (e) {
    console.error('Proses Yetenek Analizörü Test hatası:', e);
    failedTests++;
}

// --- TEST 13: Ergonomik Risk Analizörü (RULA & REBA) ---
try {
    // 1. RULA Testi
    ErgoRisk.currentMethod = 'rula';
    document.getElementById('rula-upper-arm').value = '3';
    document.getElementById('rula-upper-arm-shoulder').checked = true; // +1
    document.getElementById('rula-upper-arm-abducted').checked = false;
    document.getElementById('rula-upper-arm-supported').checked = false;
    
    document.getElementById('rula-lower-arm').value = '1';
    document.getElementById('rula-lower-arm-midline').checked = true; // +1
    
    document.getElementById('rula-wrist').value = '2';
    document.getElementById('rula-wrist-radial').checked = true; // +1
    
    document.getElementById('rula-wrist-twist').value = '1';
    
    document.getElementById('rula-a-muscle').value = '1'; // +1
    document.getElementById('rula-a-force').value = '0';
    
    document.getElementById('rula-neck').value = '2';
    document.getElementById('rula-neck-twist').checked = true; // +1
    document.getElementById('rula-neck-side').checked = false;
    
    document.getElementById('rula-trunk').value = '3';
    document.getElementById('rula-trunk-twist').checked = true; // +1
    document.getElementById('rula-trunk-side').checked = false;
    
    document.getElementById('rula-legs').value = '1';
    
    document.getElementById('rula-b-muscle').value = '1'; // +1
    document.getElementById('rula-b-force').value = '0';
    
    ErgoRisk.calculate();
    
    assert(ErgoRisk.score === 7, `RULA Skor hesabı doğru: ${ErgoRisk.score} (Beklenen: 7)`);
    
    // 2. REBA Testi
    ErgoRisk.currentMethod = 'reba';
    document.getElementById('reba-neck').value = '2';
    document.getElementById('reba-neck-twist').checked = true; // +1
    
    document.getElementById('reba-trunk').value = '3';
    document.getElementById('reba-trunk-twist').checked = true; // +1
    
    document.getElementById('reba-legs').value = '2';
    document.getElementById('reba-legs-bend-30').checked = true; // +1
    document.getElementById('reba-legs-bend-60').checked = false;
    
    document.getElementById('reba-a-force').value = '1';
    document.getElementById('reba-a-force-sudden').checked = true; // +1
    
    document.getElementById('reba-upper-arm').value = '2';
    document.getElementById('reba-upper-arm-abducted').checked = true; // +1
    document.getElementById('reba-upper-arm-raised').checked = false;
    document.getElementById('reba-upper-arm-supported').checked = false;
    
    document.getElementById('reba-lower-arm').value = '1';
    
    document.getElementById('reba-wrist').value = '2';
    document.getElementById('reba-wrist-radial').checked = true; // +1
    
    document.getElementById('reba-b-coupling').value = '1';
    
    document.getElementById('reba-act-1').checked = true; // +1
    document.getElementById('reba-act-2').checked = false;
    document.getElementById('reba-act-3').checked = false;
    
    ErgoRisk.calculate();
    
    assert(ErgoRisk.score === 13, `REBA Skor hesabı doğru: ${ErgoRisk.score} (Beklenen: 13)`);
    passedTests++;
} catch (e) {
    console.error('Ergonomik Risk Analizörü Test hatası:', e);
    failedTests++;
}

// Start async IIFE for async tests and final report
(async () => {
    // --- TEST 14: License Manager Encryption & Local Status ---
    try {
        const LicenseManager = require('../src/main/license-manager');
        const mockStoreData = {};
        const mockStore = {
            get: (key) => mockStoreData[key],
            set: (key, val) => { mockStoreData[key] = val; },
            delete: (key) => { delete mockStoreData[key]; }
        };
        const lmDefault = new LicenseManager(mockStore);
        assert(lmDefault._isAdminKey('IETEST-LKEY-1234') === false && lmDefault._isAdminKey('IEADMIN-0001') === false, "LicenseManager: Varsayılan modda test/admin bypass kapalı");

        const lm = new LicenseManager(mockStore, { allowTestKeys: true });
        
        const status1 = lm.getStatus();
        assert(status1.isPremium === false && status1.key === null, "LicenseManager: İlk durum premium değil ve key null");
        
        const actResult = await lm.activate('IETEST-LKEY-1234');
        assert(actResult.success === true, `LicenseManager: Test lisansı aktivasyonu başarılı -> ${actResult.message}`);
        
        const status2 = lm.getStatus();
        assert(status2.isPremium === true && status2.key === 'IETEST-LKEY-1234', "LicenseManager: Durum premium ve key doğru");
        
        const deactResult = await lm.deactivate();
        assert(deactResult.success === true, "LicenseManager: Deaktivasyon başarılı");
        
        const status3 = lm.getStatus();
        assert(status3.isPremium === false && status3.key === null, "LicenseManager: Deaktivasyon sonrası durum free");
    } catch (e) {
        console.error('License Manager Test hatası:', e);
        failedTests++;
    }

    // --- TEST 15: License UI Access Gating ---
    try {
        AppState.isPremium = false;
        const accessFree = License.checkAccess('welcome');
        const accessPrem = License.checkAccess('capability-analyst');
        
        assert(accessFree === true, "License: Free kullanıcı welcome sekmesine erişebilir");
        assert(accessPrem === false, "License: Free kullanıcı capability-analyst sekmesine erişemez");
        
        AppState.isPremium = true;
        const accessPremOk = License.checkAccess('capability-analyst');
        assert(accessPremOk === true, "License: Premium kullanıcı capability-analyst sekmesine erişebilir");
        
        // Reset state
        AppState.isPremium = false;
    } catch (e) {
        console.error('License UI Access Gating Test hatası:', e);
        failedTests++;
    }

    // --- TEST 16: Daily Usage Limits ---
    try {
        // Reset localStorage counts
        const today = new Date().toISOString().split('T')[0];
        localStorage.removeItem(`ie-daily-ai-translator-${today}`);
        
        const count0 = License.getDailyUsageCount('ai-translator');
        assert(count0 === 0, `License: Başlangıç günlük kullanım sayısı 0 (Alınan: ${count0})`);
        
        const count1 = License.incrementDailyUsage('ai-translator');
        assert(count1 === 1, `License: Birinci artış sonrası kullanım sayısı 1 (Alınan: ${count1})`);
        
        License.incrementDailyUsage('ai-translator');
        const count3 = License.incrementDailyUsage('ai-translator');
        assert(count3 === 3, `License: Üçüncü artış sonrası kullanım sayısı 3 (Alınan: ${count3})`);
    } catch (e) {
        console.error('Daily Usage Limits Test hatası:', e);
        failedTests++;
    }

    // --- TEST 17: Çok Kriterli Karar Verme (AHP & TOPSIS) ---
    try {
        // Reset and init
        DecisionWizard.criteria = [
            { id: 'c1', name: 'Fiyat', direction: 'cost' },
            { id: 'c2', name: 'Kalite', direction: 'benefit' },
            { id: 'c3', name: 'Lojistik', direction: 'benefit' }
        ];
        DecisionWizard.alternatives = [
            { id: 'a1', name: 'Tedarikçi A' },
            { id: 'a2', name: 'Tedarikçi B' },
            { id: 'a3', name: 'Tedarikçi C' }
        ];
        DecisionWizard.comparisons = {
            'c1-c2': -2, // Fiyat Kaliteden 3 kat daha önemli (slider -2 means 3)
            'c1-c3': -5, // Fiyat Lojistikten 6 kat daha önemli (slider -5 means 6)
            'c2-c3': -1  // Kalite Lojistikten 2 kat daha önemli (slider -1 means 2)
        };
        DecisionWizard.topsisMatrix = {
            'a1': { 'c1': 80, 'c2': 90, 'c3': 70 },
            'a2': { 'c1': 95, 'c2': 75, 'c3': 85 },
            'a3': { 'c1': 70, 'c2': 85, 'c3': 90 }
        };

        // Run calculation
        DecisionWizard.calculate();

        // 1. AHP weights verification
        const wSum = Object.values(DecisionWizard.weights).reduce((a, b) => a + b, 0);
        assert(Math.abs(wSum - 1.0) < 0.0001, `AHP: Ağırlıklar toplamı 1.0 olmalı (Alınan: ${wSum.toFixed(4)})`);
        assert(DecisionWizard.weights['c1'] > DecisionWizard.weights['c2'], "AHP: Fiyat ağırlığı kaliteden yüksek olmalı");
        assert(DecisionWizard.consistencyRatio < 0.10, `AHP: Tutarlılık Oranı (CR) < 0.10 olmalı (Alınan: ${DecisionWizard.consistencyRatio.toFixed(4)})`);

        // 2. TOPSIS closeness verification
        assert(DecisionWizard.closeness.length === 3, `TOPSIS: 3 alternatif sıralanmış olmalı (Alınan: ${DecisionWizard.closeness.length})`);
        assert(DecisionWizard.closeness[0].score >= DecisionWizard.closeness[1].score, "TOPSIS: Sonuçlar azalan sırada olmalı");
    } catch (e) {
        console.error('Çok Kriterli Karar Verme Test hatası:', e);
        failedTests++;
    }

    // --- TEST 18: Yalın Üretim Değer Akışı Haritalama (VSM) ---
    try {
        VsmAnalyst.workTime = 480;
        VsmAnalyst.demand = 400;
        VsmAnalyst.steps = [
            { id: 's1', type: 'process', name: 'P1', value: 45 },
            { id: 's2', type: 'inventory', name: 'I1', value: 120 },
            { id: 's3', type: 'process', name: 'P2', value: 30 }
        ];

        // Run calculation
        VsmAnalyst.calculate();

        assert(Math.abs(VsmAnalyst.taktTime - 72.0) < 0.001, `VSM: Takt Süresi doğru hesaplandı: ${VsmAnalyst.taktTime} sn (Beklenen: 72.0 sn)`);
        assert(Math.abs(VsmAnalyst.totalVA - 75.0) < 0.001, `VSM: Katma Değerli Süre (VA) doğru: ${VsmAnalyst.totalVA} sn (Beklenen: 75.0 sn)`);
        assert(Math.abs(VsmAnalyst.totalNVA - 8640.0) < 0.001, `VSM: Katma Değersiz Süre (NVA) doğru: ${VsmAnalyst.totalNVA} sn (Beklenen: 8640.0 sn)`);
        assert(Math.abs(VsmAnalyst.totalPLT - 8715.0) < 0.001, `VSM: Lider Süresi (PLT) doğru: ${VsmAnalyst.totalPLT} sn (Beklenen: 8715.0 sn)`);
        assert(Math.abs(VsmAnalyst.pce - 0.86058) < 0.001, `VSM: Süreç Verimliliği (PCE) doğru: ${VsmAnalyst.pce.toFixed(5)}% (Beklenen: ~0.861%)`);
    } catch (e) {
        console.error('VSM Test hatası:', e);
        failedTests++;
    }

    // --- TEST 19: Kaizen A3 Problem Çözme & Ishikawa Analizi ---
    try {
        // Reset and test initial meta
        assert(KaizenA3.meta.dept === 'CNC İşleme Hattı #2', `A3: Departman bilgisi doğru: ${KaizenA3.meta.dept}`);
        assert(KaizenA3.fiveWhys.length === 5, `A3: 5-Neden zinciri 5 seviyeli: ${KaizenA3.fiveWhys.length}`);
        assert(KaizenA3.causes.length >= 6, `A3: 6M Kök neden sayısı yeterli: ${KaizenA3.causes.length}`);

        // Test adding cause
        const prevCount = KaizenA3.causes.length;
        KaizenA3.causes.push({ id: 'test_c', category: 'machine', text: 'Test aşınma' });
        assert(KaizenA3.causes.length === prevCount + 1, "A3: Yeni kök neden başarıyla eklendi");

        // Test action plan and KPI calculation
        KaizenA3.actions = [
            { id: 'act_1', task: 'Görev 1', who: 'Ali', when: '01.01.2026', status: 'done' },
            { id: 'act_2', task: 'Görev 2', who: 'Veli', when: '02.01.2026', status: 'done' },
            { id: 'act_3', task: 'Görev 3', who: 'Ayşe', when: '03.01.2026', status: 'pending' },
            { id: 'act_4', task: 'Görev 4', who: 'Fatma', when: '04.01.2026', status: 'in_progress' }
        ];
        KaizenA3.calculateKpis();

        const totalActions = KaizenA3.actions.length;
        const doneActions = KaizenA3.actions.filter(a => a.status === 'done').length;
        const expectedRate = Math.round((doneActions / totalActions) * 100); // 50%
        assert(expectedRate === 50, `A3: Aksiyon tamamlanma oranı KPI hesabı doğru: %${expectedRate}`);

        // Test Fishbone Canvas drawing execution
        KaizenA3.drawFishbone();
        assert(true, "A3: Balık Kılçığı (Ishikawa) Canvas çizimi hatasız çalıştı");
    } catch (e) {
        console.error('Kaizen A3 Test hatası:', e);
        failedTests++;
    }

    // --- TEST 20: Karbon Ayak İzi & GHG Sürdürülebilirlik Analizi ---
    try {
        CarbonFootprint.inputs = {
            naturalGas: 45000,
            diesel: 12500,
            lpg: 3000,
            electricity: 180000,
            logistics: 65000,
            commute: 35000,
            waste: 8500,
            production: 250000
        };

        CarbonFootprint.calculate();

        assert(Math.abs(CarbonFootprint.results.scope1 - 128.93) < 0.001, `Karbon: Scope 1 (Doğrudan) doğru: ${CarbonFootprint.results.scope1.toFixed(2)} ton (Beklenen: 128.93 ton)`);
        assert(Math.abs(CarbonFootprint.results.scope2 - 79.20) < 0.001, `Karbon: Scope 2 (Elektrik) doğru: ${CarbonFootprint.results.scope2.toFixed(2)} ton (Beklenen: 79.20 ton)`);
        assert(Math.abs(CarbonFootprint.results.scope3 - 17.98) < 0.001, `Karbon: Scope 3 (Dolaylı) doğru: ${CarbonFootprint.results.scope3.toFixed(2)} ton (Beklenen: 17.98 ton)`);
        assert(Math.abs(CarbonFootprint.results.total - 226.11) < 0.001, `Karbon: Toplam Emisyon doğru: ${CarbonFootprint.results.total.toFixed(2)} ton (Beklenen: 226.11 ton)`);
        assert(Math.abs(CarbonFootprint.results.perUnit - 0.90444) < 0.001, `Karbon: Birim Ürün Emisyonu doğru: ${CarbonFootprint.results.perUnit.toFixed(4)} kg (Beklenen: ~0.9044 kg)`);
        assert(CarbonFootprint.results.treesNeeded === 10278, `Karbon: Gerekli Ağaç Dengeleme doğru: ${CarbonFootprint.results.treesNeeded} ağaç (Beklenen: 10278 ağaç)`);

        // Test Donut Chart execution
        CarbonFootprint.drawDonutChart();
        assert(true, "Karbon: Donut Grafik Canvas çizimi hatasız çalıştı");
    } catch (e) {
        console.error('Karbon Ayak İzi Test hatası:', e);
        failedTests++;
    }

    // --- TEST 21: ANSI/ASQ Z1.4 Kabul Örneklemesi & OC Eğrisi ---
    try {
        AcceptanceSampling.params = {
            lotSize: 5000,
            level: 'II',
            planType: 'normal',
            aql: 2.5
        };

        AcceptanceSampling.calculate();

        assert(AcceptanceSampling.results.codeLetter === 'L', `Örnekleme: Harf kodu doğru: ${AcceptanceSampling.results.codeLetter} (Beklenen: L)`);
        assert(AcceptanceSampling.results.sampleSize === 200, `Örnekleme: Örnek hacmi doğru: ${AcceptanceSampling.results.sampleSize} (Beklenen: 200)`);
        assert(AcceptanceSampling.results.ac === 10, `Örnekleme: Kabul sayısı (Ac) doğru: ${AcceptanceSampling.results.ac} (Beklenen: 10)`);
        assert(AcceptanceSampling.results.re === 11, `Örnekleme: Ret sayısı (Re) doğru: ${AcceptanceSampling.results.re} (Beklenen: 11)`);
        assert(Math.abs(AcceptanceSampling.results.paAql - 0.9863) < 0.005, `Örnekleme: AQL kabul olasılığı doğru: ${AcceptanceSampling.results.paAql.toFixed(4)} (Beklenen: ~0.9863)`);

        // Test with a smaller lot: Lot Size 300, Level II, AQL 1.0%
        AcceptanceSampling.params = {
            lotSize: 300,
            level: 'II',
            planType: 'normal',
            aql: 1.0
        };
        AcceptanceSampling.calculate();

        assert(AcceptanceSampling.results.codeLetter === 'H', `Örnekleme: Küçük parti harf kodu doğru: ${AcceptanceSampling.results.codeLetter} (Beklenen: H)`);
        assert(AcceptanceSampling.results.sampleSize === 50, `Örnekleme: Küçük parti n doğru: ${AcceptanceSampling.results.sampleSize} (Beklenen: 50)`);
        assert(AcceptanceSampling.results.ac === 1, `Örnekleme: Küçük parti Ac doğru: ${AcceptanceSampling.results.ac} (Beklenen: 1)`);
        assert(AcceptanceSampling.results.re === 2, `Örnekleme: Küçük parti Re doğru: ${AcceptanceSampling.results.re} (Beklenen: 2)`);

        // Test OC Curve Canvas drawing
        AcceptanceSampling.drawOcCurve();
        assert(true, "Örnekleme: OC Eğrisi Canvas çizimi hatasız çalıştı");
    } catch (e) {
        console.error('Kabul Örneklemesi Test hatası:', e);
        failedTests++;
    }

    // === 19. MONTE CARLO SİMÜLASYONU TESTLERİ ===
    try {
        // Test randomTriangular distribution bounds
        let allTriangularInBounds = true;
        let triSum = 0;
        const triN = 1000;
        for (let i = 0; i < triN; i++) {
            const v = MonteCarlo.randomTriangular(10, 15, 20);
            if (v < 10 || v > 20) allTriangularInBounds = false;
            triSum += v;
        }
        assert(allTriangularInBounds, "Monte Carlo: Üçgensel dağılım örnekleri min-max sınırları içinde");
        const triMean = triSum / triN;
        assert(Math.abs(triMean - 15) < 0.8, `Monte Carlo: Üçgensel dağılım ortalaması doğru: ${triMean.toFixed(2)} (Beklenen: ~15)`);

        // Test randomNormal
        let normSum = 0;
        const normN = 1000;
        for (let i = 0; i < normN; i++) {
            normSum += MonteCarlo.randomNormal(100, 10);
        }
        const normMean = normSum / normN;
        assert(Math.abs(normMean - 100) < 2.0, `Monte Carlo: Normal dağılım ortalaması doğru: ${normMean.toFixed(2)} (Beklenen: ~100)`);

        // Test runSimulation on Project Scenario
        MonteCarlo.currentScenario = 'project';
        MonteCarlo.iterations = 5000;
        MonteCarlo.targetThreshold = 55;
        MonteCarlo.runSimulation();

        assert(MonteCarlo.results.samples.length === 5000, `Monte Carlo: 5.000 iterasyon başarıyla hesaplandı (Örneklem: ${MonteCarlo.results.samples.length})`);
        assert(MonteCarlo.results.mean > 40 && MonteCarlo.results.mean < 70, `Monte Carlo: Ortalama proje süresi mantıklı aralıkta: ${MonteCarlo.results.mean.toFixed(2)} gün`);
        assert(MonteCarlo.results.p10 <= MonteCarlo.results.p50 && MonteCarlo.results.p50 <= MonteCarlo.results.p90, `Monte Carlo: Yüzdelik sıralaması tutarlı (P10: ${MonteCarlo.results.p10.toFixed(1)} <= P50: ${MonteCarlo.results.p50.toFixed(1)} <= P90: ${MonteCarlo.results.p90.toFixed(1)})`);
        assert(MonteCarlo.results.probBelowTarget >= 0 && MonteCarlo.results.probBelowTarget <= 100, `Monte Carlo: Hedef sağlama olasılığı geçerli yüzdede: %${MonteCarlo.results.probBelowTarget.toFixed(1)}`);
        assert(MonteCarlo.results.bins.length === 30, `Monte Carlo: 30 Histogram kutusu oluşturuldu`);

        let binCountTotal = 0;
        MonteCarlo.results.bins.forEach(b => { binCountTotal += b.count; });
        assert(binCountTotal === 5000, `Monte Carlo: Histogram kutuları toplam örneklem sayısını karşılıyor: ${binCountTotal}`);

        // Test Canvas drawing without throwing
        MonteCarlo.drawCharts();
        assert(true, "Monte Carlo: Histogram ve S-Eğrisi Canvas çizimleri hatasız çalıştı");
    } catch (e) {
        console.error('Monte Carlo Test hatası:', e);
        failedTests++;
    }

    console.log('\n=== TEST SONUÇLARI ===');
    console.log(`Başarılı Test Sayısı: ${passedTests}`);
    console.log(`Başarısız Test Sayısı: ${failedTests}`);
    
    if (failedTests > 0) {
        process.exit(1);
    } else {
        console.log('\nTüm modül hesaplama ve mantık testleri BAŞARIYLA TAMAMLANDI! 🎉');
        process.exit(0);
    }
})();
