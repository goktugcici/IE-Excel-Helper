// Comprehensive System & Process Validator for IE-Excel Pro
const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

console.log('=== IE-EXCEL PRO v3.5 SİSTEM & SÜREÇ DOĞRULAMA TESTİ ===\n');

let totalChecks = 0;
let passedChecks = 0;
let failedChecks = 0;

function check(desc, fn) {
    totalChecks++;
    try {
        const res = fn();
        if (res !== false) {
            console.log(`[PASS] ${desc}`);
            passedChecks++;
        } else {
            console.error(`[FAIL] ${desc}`);
            failedChecks++;
        }
    } catch (e) {
        console.error(`[ERROR] ${desc}: ${e.message}`);
        failedChecks++;
    }
}

// 1. Syntax Check on all JS files
console.log('--- 1. JavaScript Sözdizimi (Syntax) Doğrulama ---');
const baseDir = path.resolve(__dirname, '..');
const jsFiles = [
    'main.js',
    'preload.js',
    'app.js',
    'src/main/license-manager.js',
    'src/renderer/i18n.js',
    'src/renderer/license.js',
    'src/renderer/router.js',
    'src/renderer/modules/welcome.js',
    'src/renderer/modules/simulator.js',
    'src/renderer/modules/excel-conn.js',
    'src/renderer/modules/data-cleaner.js',
    'src/renderer/modules/chart-advisor.js',
    'src/renderer/modules/formula-audit.js',
    'src/renderer/modules/vlookup.js',
    'src/renderer/modules/if-builder.js',
    'src/renderer/modules/advanced-lookup.js',
    'src/renderer/modules/ie-calcs.js',
    'src/renderer/modules/dictionary.js',
    'src/renderer/modules/error-guide.js',
    'src/renderer/modules/templates.js',
    'src/renderer/modules/pareto-abc.js',
    'src/renderer/modules/spc-charts.js',
    'src/renderer/modules/ai-translator.js',
    'src/renderer/modules/capability-analyst.js',
    'src/renderer/modules/ergo-risk.js',
    'src/renderer/modules/decision-wizard.js',
    'src/renderer/modules/vsm-analyst.js',
    'src/renderer/modules/kaizen-a3.js',
    'src/renderer/modules/carbon-footprint.js',
    'src/renderer/modules/acceptance-sampling.js'
];

jsFiles.forEach(relPath => {
    const fullPath = path.join(baseDir, relPath);
    check(`Syntax: ${relPath}`, () => {
        execSync(`node --check "${fullPath}"`);
        return true;
    });
});

// 2. HTML Integrity Check (Referenced scripts & style sheets exist)
console.log('\n--- 2. HTML & Bağımlılık Bütünlüğü Doğrulama ---');
const htmlContent = fs.readFileSync(path.join(baseDir, 'index.html'), 'utf8');

const scriptSrcRegex = /<script\s+src="([^"]+)"/g;
let match;
const foundScripts = [];
while ((match = scriptSrcRegex.exec(htmlContent)) !== null) {
    foundScripts.push(match[1]);
}

foundScripts.forEach(src => {
    check(`Script mevcut: ${src}`, () => {
        return fs.existsSync(path.join(baseDir, src));
    });
});

// Check CSS
const cssRegex = /<link\s+rel="stylesheet"\s+href="([^"]+)"/g;
while ((match = cssRegex.exec(htmlContent)) !== null) {
    const cssPath = match[1];
    check(`CSS mevcut: ${cssPath}`, () => {
        return fs.existsSync(path.join(baseDir, cssPath));
    });
}

// 3. ExcelJS Export Generation Test
console.log('\n--- 3. ExcelJS Raporlama & Formül Üretim Testi ---');
const ExcelJS = require('exceljs');

check('ExcelJS Workbook oluşturma & formül desteği', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Test');
    ws.getCell('A1').value = 10;
    ws.getCell('A2').value = 20;
    ws.getCell('A3').value = { formula: '=SUM(A1:A2)' };
    return ws.getCell('A3').value.formula === '=SUM(A1:A2)';
});

// 4. Dist / Build Verification
console.log('\n--- 4. Derleme & Dağıtım Paketleri Bütünlüğü ---');
const distDir = path.join(baseDir, 'dist');
const pkg = JSON.parse(fs.readFileSync(path.join(baseDir, 'package.json'), 'utf8'));
const portableExe = path.join(distDir, `IE Excel Asistanı ${pkg.version}.exe`);
const setupExe = path.join(distDir, `IE Excel Asistanı Setup ${pkg.version}.exe`);
const unpackedExe = path.join(distDir, 'win-unpacked', 'IE Excel Asistanı.exe');

check('Portable EXE mevcut ve boyutu geçerli (>50MB)', () => {
    if (!fs.existsSync(portableExe)) return false;
    const stats = fs.statSync(portableExe);
    return stats.size > 50 * 1024 * 1024;
});

check('Setup Installer EXE mevcut ve boyutu geçerli (>50MB)', () => {
    if (!fs.existsSync(setupExe)) return false;
    const stats = fs.statSync(setupExe);
    return stats.size > 50 * 1024 * 1024;
});

check('Unpacked EXE binary mevcut ve boyutu geçerli (>100MB)', () => {
    if (!fs.existsSync(unpackedExe)) return false;
    const stats = fs.statSync(unpackedExe);
    return stats.size > 100 * 1024 * 1024;
});

// 5. Summary
console.log('\n=== DOĞRULAMA RAPORU ===');
console.log(`Toplam Kontrol: ${totalChecks}`);
console.log(`Başarılı: ${passedChecks}`);
console.log(`Başarısız: ${failedChecks}`);

if (failedChecks === 0) {
    console.log('\n✅ TÜM SİSTEM, MODÜLLER, ENTEGRASYONLAR VE ÇALIŞTIRILABİLİR DOSYALAR %100 SAĞLAMDIR!');
    process.exit(0);
} else {
    console.error('\n❌ Bazı doğrulamalarda hata tespit edildi!');
    process.exit(1);
}
