// Comprehensive Test & Analysis Runner for IE-Excel Pro
// Runs static analysis, DOM checks, unit tests, IPC parity, template audits, and binary integrity.

const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

console.log('╔═══════════════════════════════════════════════════════════════╗');
console.log('║       IE-EXCEL PRO — KAPSAMLI ANALİZ VE TEST SÜRECİ           ║');
console.log('╚═══════════════════════════════════════════════════════════════╝\n');

const projectRoot = path.resolve(__dirname, '..');
let sectionCount = 0;
let totalTests = 0;
let passedTests = 0;
let failedTests = 0;
const failureDetails = [];

function runCheck(category, name, testFn) {
    totalTests++;
    try {
        const result = testFn();
        if (result === true || result === undefined) {
            console.log(`  [PASS] ${name}`);
            passedTests++;
        } else {
            console.error(`  [FAIL] ${name} -> ${result}`);
            failedTests++;
            failureDetails.push(`[${category}] ${name}: ${result}`);
        }
    } catch (err) {
        console.error(`  [FAIL] ${name} -> Hata: ${err.message}`);
        failedTests++;
        failureDetails.push(`[${category}] ${name}: ${err.message}`);
    }
}

// ─────────────────────────────────────────────────────────────
// 1. STATİK KOD ANALİZİ & SÖZDİZİMİ (SYNTAX CHECK)
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 1: JavaScript Sözdizimi ve Statik Kod Analizi');

function getAllJsFiles(dir, fileList = []) {
    const files = fs.readdirSync(dir);
    for (const file of files) {
        const fullPath = path.join(dir, file);
        const relPath = path.relative(projectRoot, fullPath);
        if (file === 'node_modules' || file === 'dist' || file === '.git' || file === 'scratch') continue;
        
        const stat = fs.statSync(fullPath);
        if (stat.isDirectory()) {
            getAllJsFiles(fullPath, fileList);
        } else if (file.endsWith('.js')) {
            fileList.push(relPath);
        }
    }
    return fileList;
}

const allJsFiles = getAllJsFiles(projectRoot);
// Add root files
if (fs.existsSync(path.join(projectRoot, 'main.js'))) allJsFiles.unshift('main.js');
if (fs.existsSync(path.join(projectRoot, 'preload.js'))) allJsFiles.unshift('preload.js');
if (fs.existsSync(path.join(projectRoot, 'app.js'))) allJsFiles.unshift('app.js');

// Unique files
const uniqueJsFiles = [...new Set(allJsFiles)];

uniqueJsFiles.forEach(file => {
    runCheck('Syntax', `Sözdizimi Denetimi: ${file}`, () => {
        const fullPath = path.join(projectRoot, file);
        execSync(`node --check "${fullPath}"`);
        return true;
    });
});

// ─────────────────────────────────────────────────────────────
// 2. DOM & UI ELEMENTLERİ BÜTÜNLÜĞÜ (HTML INTEGRITY)
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 2: HTML DOM ve UI Arayüz Bütünlüğü');

const htmlPath = path.join(projectRoot, 'index.html');
const htmlSource = fs.readFileSync(htmlPath, 'utf8');

// Test critical UI elements in Header and App
const essentialIds = [
    'btn-premium-header',
    'lang-switch',
    'sep-char',
    'theme-toggle',
    'excel-connection-status',
    'btn-about-modal',
    'about-modal',
    'btn-close-about',
    'btn-ok-about',
    'license-modal',
    'license-key-input',
    'btn-activate-license',
    'btn-deactivate-license',
    'btn-cancel-license',
    'btn-close-license',
    'license-status-msg',
    'paywall-modal',
    'btn-close-paywall',
    'btn-select-excel',
    'btn-remove-excel',
    'excel-details-block',
    'loaded-file-name',
    'excel-sheet-select',
    'excel-import-preview-table',
    'welcome-btn-upload-excel',
    'btn-audit-formulas',
    'audit-stats-badge',
    'btn-download-xlsx'
];

essentialIds.forEach(id => {
    runCheck('DOM', `Element ID Mevcut: #${id}`, () => {
        const hasId = htmlSource.includes(`id="${id}"`) || htmlSource.includes(`id='${id}'`);
        return hasId ? true : `HTML içinde '#${id}' bulunamadı!`;
    });
});

// Verify that the removed cramped sidebar footer is truly gone
runCheck('DOM', 'Sol menü altındaki sıkışık footer (sidebar-footer) kaldırılmış', () => {
    const hasFooter = htmlSource.includes('class="sidebar-footer"') || htmlSource.includes("class='sidebar-footer'");
    return !hasFooter ? true : 'Hata: sidebar-footer sınıfı hala index.html içinde!';
});

// ─────────────────────────────────────────────────────────────
// 3. IPC KÖPRÜSÜ VE API PARİTESİ (IPC PARITY)
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 3: Electron IPC Kanalları ve Preload Paritesi');

const preloadSource = fs.readFileSync(path.join(projectRoot, 'preload.js'), 'utf8');
const ipcHandlerSource = fs.readFileSync(path.join(projectRoot, 'src/main/ipc-handlers.js'), 'utf8');

// Extract all ipcRenderer.invoke('channel')
const invokeRegex = /ipcRenderer\.invoke\(\s*['"]([^'"]+)['"]/g;
const invokedChannels = [];
let invokeMatch;
while ((invokeMatch = invokeRegex.exec(preloadSource)) !== null) {
    invokedChannels.push(invokeMatch[1]);
}

invokedChannels.forEach(channel => {
    runCheck('IPC', `IPC Kanalı Tanımlı: ${channel}`, () => {
        const isHandled = ipcHandlerSource.includes(`'${channel}'`) || ipcHandlerSource.includes(`"${channel}"`);
        return isHandled ? true : `ipc-handlers.js içinde '${channel}' tanımlanmamış!`;
    });
});

// ─────────────────────────────────────────────────────────────
// 4. ŞABLON KÜTÜPHANESİ BÜTÜNLÜĞÜ (35+ TEMPLATES AUDIT)
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 4: 35+ Hazır Excel Şablon Kütüphanesi Bütünlüğü');

const templatesDir = path.join(projectRoot, 'templates');
runCheck('Templates', 'templates/ klasörü mevcut', () => {
    return fs.existsSync(templatesDir);
});

if (fs.existsSync(templatesDir)) {
    const templateFiles = fs.readdirSync(templatesDir).filter(f => f.endsWith('.xlsx'));
    runCheck('Templates', `En az 30 adet .xlsx şablon dosyası mevcut (Bulunan: ${templateFiles.length})`, () => {
        return templateFiles.length >= 30 ? true : `Yalnızca ${templateFiles.length} şablon bulundu!`;
    });

    let nonZeroCount = 0;
    templateFiles.forEach(tf => {
        const stat = fs.statSync(path.join(templatesDir, tf));
        if (stat.size > 1024) nonZeroCount++;
    });

    runCheck('Templates', `Tüm şablon dosyaları geçerli boyutta (>1KB) (${nonZeroCount}/${templateFiles.length})`, () => {
        return nonZeroCount === templateFiles.length ? true : `${templateFiles.length - nonZeroCount} dosya geçersiz boyutta!`;
    });
}

// ─────────────────────────────────────────────────────────────
// 5. EXCELJS VE VERİ MOTORU TESTİ
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 5: ExcelJS Raporlama ve Hesaplama Motoru');

const ExcelJS = require('exceljs');

runCheck('ExcelJS', 'ExcelJS Workbook ve Worksheet oluşturma', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('TestSheet');
    return ws.name === 'TestSheet';
});

runCheck('ExcelJS', 'Formül ve Stil Desteği', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Kayıt');
    ws.getCell('A1').value = 'Üretim';
    ws.getCell('B1').value = 500;
    ws.getCell('B2').value = 450;
    ws.getCell('B3').value = { formula: '=SUM(B1:B2)' };
    return ws.getCell('B3').value.formula === '=SUM(B1:B2)';
});

// ─────────────────────────────────────────────────────────────
// 6. MATEMATİKSEL BİRİM TESTLERİ (109 TEST)
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 6: Birim Matematik, Algoritma ve Lisans Motoru Testleri');

try {
    const testSuitePath = path.join(__dirname, 'test-suite.js');
    execSync(`node "${testSuitePath}"`, { stdio: 'inherit' });
    runCheck('UnitTests', '109 Birim Testinin Tamamı (test-suite.js)', () => true);
} catch (err) {
    runCheck('UnitTests', '109 Birim Testinin Tamamı (test-suite.js)', () => `Test suite çalışırken hata verdi: ${err.message}`);
}

// ─────────────────────────────────────────────────────────────
// 7. KURULU MASAÜSTÜ UYGULAMASI VE PAKET DOĞRULAMASI
// ─────────────────────────────────────────────────────────────
console.log('\n📌 BÖLÜM 7: Dağıtım & Kurulu Masaüstü Binary Bütünlüğü');

const installedAsar = 'G:\\excelhelper\\ie-excel-helper\\resources\\app.asar';
runCheck('Deployment', `Kurulu uygulama app.asar mevcut (${installedAsar})`, () => {
    if (!fs.existsSync(installedAsar)) return 'app.asar dosyası bulunamadı!';
    const stat = fs.statSync(installedAsar);
    return stat.size > 20 * 1024 * 1024 ? true : `app.asar boyutu beklenenden küçük: ${stat.size} bayt`;
});

const installedExe = 'G:\\excelhelper\\ie-excel-helper\\IE Excel Asistanı.exe';
runCheck('Deployment', `Kurulu uygulama EXE mevcut (${installedExe})`, () => {
    if (!fs.existsSync(installedExe)) return 'IE Excel Asistanı.exe dosyası bulunamadı!';
    const stat = fs.statSync(installedExe);
    return stat.size > 50 * 1024 * 1024 ? true : `EXE boyutu beklenenden küçük: ${stat.size} bayt`;
});

const unpackedAsar = path.join(projectRoot, 'dist/win-unpacked/resources/app.asar');
runCheck('Deployment', `Derlenen win-unpacked app.asar senkronize`, () => {
    if (!fs.existsSync(unpackedAsar)) return 'dist win-unpacked app.asar bulunamadı!';
    const statUnpacked = fs.statSync(unpackedAsar);
    const statInstalled = fs.statSync(installedAsar);
    return statUnpacked.size === statInstalled.size ? true : `Boyut uyumsuzluğu: Unpacked=${statUnpacked.size}, Installed=${statInstalled.size}`;
});

// ─────────────────────────────────────────────────────────────
// ÖZET VE SONUÇ RAPORU
// ─────────────────────────────────────────────────────────────
console.log('\n╔═══════════════════════════════════════════════════════════════╗');
console.log('║                     TEST VE ANALİZ RAPORU                     ║');
console.log('╚═══════════════════════════════════════════════════════════════╝');
console.log(`Toplam Kontrol Edilen Madde : ${totalTests}`);
console.log(`Başarılı Test Sayısı        : ${passedTests}`);
console.log(`Başarısız Test Sayısı       : ${failedTests}`);

if (failedTests === 0) {
    console.log('\n🌟 TÜM SİSTEM, MODÜLLER, ARAYÜZ ELEMANLARI VE DAĞITIM PAKETLERİ %100 BAŞARILIDIR!');
    process.exit(0);
} else {
    console.error('\n⚠️ Bazı testlerde hata bulundu:');
    failureDetails.forEach(f => console.error(`  - ${f}`));
    process.exit(1);
}
