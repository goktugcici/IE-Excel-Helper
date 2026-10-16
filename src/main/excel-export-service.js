// IE-Excel Pro v3.5.0 — Merkezi Özel Excel Dışa Aktarım Servisi
// Main process tarafında Node.js + ExcelJS ile güvenli rapor oluşturma motoru

const ExcelJS = require('exceljs');

/**
 * 1-tabanlı sütun indeksini Excel sütun harfine çevirir (1 -> A, 26 -> Z, 27 -> AA, 702 -> ZZ, 703 -> AAA ...)
 */
function getExcelColumnName(colIndex) {
    let dividend = colIndex;
    let columnName = '';
    while (dividend > 0) {
        const modulo = (dividend - 1) % 26;
        columnName = String.fromCharCode(65 + modulo) + columnName;
        dividend = Math.floor((dividend - modulo) / 26);
    }
    return columnName;
}

const ExcelExportService = {
    /**
     * Rapor tipine göre uygun Excel üreticisini çalıştırır
     */
    async exportReport(reportType, filePath, data, lang = 'TR') {
        switch (reportType) {
            case 'acceptance-sampling':
                return await this.exportSamplingReport(filePath, data, lang);
            case 'carbon-footprint':
                return await this.exportCarbonReport(filePath, data, lang);
            case 'vsm-analyst':
                return await this.exportVsmReport(filePath, data, lang);
            case 'kaizen-a3':
                return await this.exportKaizenA3Report(filePath, data, lang);
            case 'decision-wizard':
                return await this.exportDecisionReport(filePath, data, lang);
            default:
                throw new Error(`Bilinmeyen rapor türü: ${reportType}`);
        }
    },

    /**
     * 1. KABUL ÖRNEKLEMESİ (ANSI/ASQ Z1.4)
     */
    async exportSamplingReport(filePath, data, lang) {
        const { params, results } = data;
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Kabul Örneklemesi Z1.4');
        sheet.views = [{ showGridLines: true }];

        const navyHeader = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
        const subHeader = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } };
        const softBlue = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDF2F8' } };
        const alertGreen = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };

        const titleFont = { name: 'Segoe UI', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
        const whiteBold = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
        const boldFont = { name: 'Segoe UI', size: 10, bold: true };
        const regularFont = { name: 'Segoe UI', size: 10 };

        const borderStyle = {
            top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            right: { style: 'thin', color: { argb: 'FFBFBFBF' } }
        };

        // Başlık (A1:E1)
        sheet.mergeCells('A1:E1');
        const titleCell = sheet.getCell('A1');
        titleCell.value = lang === 'TR' ? 'GİRİŞ KALİTE KONTROL & KABUL ÖRNEKLEME PLANI (ANSI/ASQ Z1.4)' : 'INCOMING QUALITY CONTROL & ACCEPTANCE SAMPLING PLAN (ANSI/ASQ Z1.4)';
        titleCell.font = titleFont;
        titleCell.fill = navyHeader;
        titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
        sheet.getRow(1).height = 30;

        // Parametreler Bloğu (Row 3-7)
        const paramRows = [
            [lang === 'TR' ? 'Parti / Lot Büyüklüğü (N):' : 'Lot Size (N):', params.lotSize, lang === 'TR' ? 'Adet' : 'Units'],
            [lang === 'TR' ? 'Muayene Seviyesi (Inspection Level):' : 'Inspection Level:', `Seviye ${params.level}`, lang === 'TR' ? 'Genel Muayene' : 'General Inspection'],
            [lang === 'TR' ? 'Kabul Edilebilir Kalite Seviyesi (AQL):' : 'Acceptable Quality Limit (AQL):', `${params.aql}%`, lang === 'TR' ? 'Kritik Eşik' : 'Threshold'],
            [lang === 'TR' ? 'Örneklem Harf Kodu (Code Letter):' : 'Sample Size Code Letter:', results.codeLetter, 'Tablo I'],
            [lang === 'TR' ? 'Gereken Örnek Boyutu (n):' : 'Required Sample Size (n):', results.sampleSize, lang === 'TR' ? 'Parça' : 'Pcs']
        ];

        paramRows.forEach((p, idx) => {
            const r = 3 + idx;
            sheet.getCell(`A${r}`).value = p[0];
            sheet.getCell(`A${r}`).font = boldFont;
            sheet.getCell(`A${r}`).border = borderStyle;

            sheet.getCell(`B${r}`).value = p[1];
            sheet.getCell(`B${r}`).font = boldFont;
            sheet.getCell(`B${r}`).border = borderStyle;
            sheet.getCell(`B${r}`).alignment = { horizontal: 'center' };

            sheet.getCell(`C${r}`).value = p[2];
            sheet.getCell(`C${r}`).font = regularFont;
            sheet.getCell(`C${r}`).border = borderStyle;
        });

        // Kabul / Ret Kriterleri (Row 9-11)
        sheet.mergeCells('A9:C9');
        sheet.getCell('A9').value = lang === 'TR' ? 'KABUL & RET KRİTERLERİ (Tek Katlı Normal Muayene)' : 'ACCEPTANCE & REJECTION CRITERIA (Single Sampling)';
        sheet.getCell('A9').font = whiteBold;
        sheet.getCell('A9').fill = subHeader;

        sheet.getCell('A10').value = lang === 'TR' ? 'Kabul Sayısı (Ac):' : 'Acceptance Number (Ac):';
        sheet.getCell('A10').font = boldFont;
        sheet.getCell('A10').border = borderStyle;
        sheet.getCell('B10').value = results.ac;
        sheet.getCell('B10').font = { name: 'Segoe UI', size: 12, bold: true, color: { argb: 'FF006100' } };
        sheet.getCell('B10').fill = alertGreen;
        sheet.getCell('B10').alignment = { horizontal: 'center' };
        sheet.getCell('B10').border = borderStyle;
        sheet.getCell('C10').value = lang === 'TR' ? `Kusurlu sayısı <= ${results.ac} ise parti KABUL edilir.` : `Lot is ACCEPTED if defect count <= ${results.ac}`;
        sheet.getCell('C10').font = regularFont;
        sheet.getCell('C10').border = borderStyle;

        sheet.getCell('A11').value = lang === 'TR' ? 'Ret Sayısı (Re):' : 'Rejection Number (Re):';
        sheet.getCell('A11').font = boldFont;
        sheet.getCell('A11').border = borderStyle;
        sheet.getCell('B11').value = results.re;
        sheet.getCell('B11').font = { name: 'Segoe UI', size: 12, bold: true, color: { argb: 'FF9C0006' } };
        sheet.getCell('B11').alignment = { horizontal: 'center' };
        sheet.getCell('B11').border = borderStyle;
        sheet.getCell('C11').value = lang === 'TR' ? `Kusurlu sayısı >= ${results.re} ise parti RET edilir.` : `Lot is REJECTED if defect count >= ${results.re}`;
        sheet.getCell('C11').font = regularFont;
        sheet.getCell('C11').border = borderStyle;

        // OC Eğrisi Olasılık Tablosu (Row 13-25)
        sheet.mergeCells('A13:C13');
        sheet.getCell('A13').value = 'OPERATING CHARACTERISTIC (OC) EĞRİSİ ANALİZ TABLOSU';
        sheet.getCell('A13').font = whiteBold;
        sheet.getCell('A13').fill = subHeader;

        sheet.getCell('A14').value = lang === 'TR' ? 'Parti Kusur Oranı (p)' : 'Defect Fraction (p)';
        sheet.getCell('B14').value = lang === 'TR' ? 'Ortalama Kusurlu (n * p)' : 'Expected Defects (n * p)';
        sheet.getCell('C14').value = lang === 'TR' ? 'Kabul Olasılığı (Pa)' : 'Acceptance Probability (Pa)';

        ['A', 'B', 'C'].forEach(col => {
            sheet.getCell(`${col}14`).font = boldFont;
            sheet.getCell(`${col}14`).fill = softBlue;
            sheet.getCell(`${col}14`).border = borderStyle;
            sheet.getCell(`${col}14`).alignment = { horizontal: 'center' };
        });

        const pPoints = [0.005, 0.010, 0.015, 0.020, 0.025, 0.030, 0.040, 0.050, 0.075, 0.100];
        pPoints.forEach((pVal, idx) => {
            const r = 15 + idx;
            sheet.getCell(`A${r}`).value = pVal;
            sheet.getCell(`A${r}`).numFmt = '0.0%';
            sheet.getCell(`A${r}`).border = borderStyle;

            sheet.getCell(`B${r}`).value = { formula: `=A${r}*$B$7` };
            sheet.getCell(`B${r}`).numFmt = '0.00';
            sheet.getCell(`B${r}`).border = borderStyle;

            sheet.getCell(`C${r}`).value = { formula: `=POISSON.DIST($B$10, B${r}, TRUE)` };
            sheet.getCell(`C${r}`).numFmt = '0.0%';
            sheet.getCell(`C${r}`).border = borderStyle;
            sheet.getCell(`C${r}`).font = boldFont;
        });

        sheet.columns = [
            { width: 34 },
            { width: 22 },
            { width: 42 },
            { width: 15 },
            { width: 15 }
        ];

        await workbook.xlsx.writeFile(filePath);
        return { success: true };
    },

    /**
     * 2. KARBON AYAK İZİ (GHG Protocol Scope 1-2-3)
     */
    async exportCarbonReport(filePath, data, lang) {
        const { inputs, factors } = data;
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Karbon Ayak İzi & GHG');
        sheet.views = [{ showGridLines: true }];

        const headerDark = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A1E' } };
        const scope1Color = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE4D6' } };
        const scope2Color = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        const scope3Color = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
        const totalColor = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6E0B4' } };

        const titleFont = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
        const boldFont = { name: 'Segoe UI', size: 10, bold: true };
        const regularFont = { name: 'Segoe UI', size: 10 };

        const borderStyle = {
            top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            right: { style: 'thin', color: { argb: 'FFBFBFBF' } }
        };

        // Başlık (A1:F1)
        sheet.mergeCells('A1:F1');
        const titleCell = sheet.getCell('A1');
        titleCell.value = lang === 'TR' ? 'KURUMSAL KARBON AYAK İZİ & SERA GAZI (GHG) HESAPLAMA RAPORU' : 'CORPORATE CARBON FOOTPRINT & GHG EMISSION REPORT';
        titleCell.font = titleFont;
        titleCell.fill = headerDark;
        titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
        sheet.getRow(1).height = 32;

        // Tablo Başlıkları (Row 3)
        const headers = lang === 'TR' 
            ? ['Kapsam (Scope)', 'Faaliyet / Emisyon Kaynağı', 'Yıllık Tüketim', 'Birim', 'Emisyon Faktörü (kg CO₂e)', 'Toplam Emisyon (ton CO₂e)']
            : ['Scope', 'Emission Source', 'Annual Consumption', 'Unit', 'Emission Factor (kg CO₂e)', 'Total Emissions (t CO₂e)'];
        sheet.getRow(3).values = headers;
        sheet.getRow(3).height = 24;

        ['A', 'B', 'C', 'D', 'E', 'F'].forEach(col => {
            sheet.getCell(`${col}3`).font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
            sheet.getCell(`${col}3`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2E5A2E' } };
            sheet.getCell(`${col}3`).alignment = { horizontal: 'center', vertical: 'middle' };
            sheet.getCell(`${col}3`).border = borderStyle;
        });

        // Scope 1
        const scope1Data = [
            ['Kapsam 1 (Doğrudan)', 'Doğalgaz Tüketimi (Isınma & Proses)', inputs.naturalGas, 'm³', factors.naturalGas],
            ['Kapsam 1 (Doğrudan)', 'Dizel / Akaryakıt (Forklift & Araçlar)', inputs.diesel, 'Litre', factors.diesel],
            ['Kapsam 1 (Doğrudan)', 'LPG Tüketimi', inputs.lpg, 'Litre', factors.lpg]
        ];

        scope1Data.forEach((row, idx) => {
            const r = 4 + idx;
            sheet.getCell(`A${r}`).value = row[0];
            sheet.getCell(`B${r}`).value = row[1];
            sheet.getCell(`C${r}`).value = row[2];
            sheet.getCell(`D${r}`).value = row[3];
            sheet.getCell(`E${r}`).value = row[4];
            sheet.getCell(`F${r}`).value = { formula: `=C${r}*E${r}/1000` };

            ['A', 'B', 'C', 'D', 'E', 'F'].forEach(col => {
                sheet.getCell(`${col}${r}`).border = borderStyle;
                sheet.getCell(`${col}${r}`).font = regularFont;
                sheet.getCell(`${col}${r}`).fill = scope1Color;
            });
            sheet.getCell(`C${r}`).numFmt = '#,##0';
            sheet.getCell(`E${r}`).numFmt = '0.00';
            sheet.getCell(`F${r}`).numFmt = '#,##0.00';
        });

        sheet.mergeCells('A7:E7');
        sheet.getCell('A7').value = lang === 'TR' ? 'Kapsam 1 Toplamı:' : 'Scope 1 Total:';
        sheet.getCell('A7').font = boldFont;
        sheet.getCell('A7').alignment = { horizontal: 'right' };
        sheet.getCell('A7').border = borderStyle;
        sheet.getCell('F7').value = { formula: '=SUM(F4:F6)' };
        sheet.getCell('F7').font = boldFont;
        sheet.getCell('F7').fill = scope1Color;
        sheet.getCell('F7').border = borderStyle;
        sheet.getCell('F7').numFmt = '#,##0.00';

        // Scope 2
        sheet.getCell('A9').value = 'Kapsam 2 (Elektrik)';
        sheet.getCell('B9').value = 'Şebeke Elektriği Tüketimi';
        sheet.getCell('C9').value = inputs.electricity;
        sheet.getCell('D9').value = 'kWh';
        sheet.getCell('E9').value = factors.electricity;
        sheet.getCell('F9').value = { formula: '=C9*E9/1000' };

        ['A', 'B', 'C', 'D', 'E', 'F'].forEach(col => {
            sheet.getCell(`${col}9`).border = borderStyle;
            sheet.getCell(`${col}9`).font = regularFont;
            sheet.getCell(`${col}9`).fill = scope2Color;
        });
        sheet.getCell('C9').numFmt = '#,##0';
        sheet.getCell('E9').numFmt = '0.00';
        sheet.getCell('F9').numFmt = '#,##0.00';

        sheet.mergeCells('A10:E10');
        sheet.getCell('A10').value = lang === 'TR' ? 'Kapsam 2 Toplamı:' : 'Scope 2 Total:';
        sheet.getCell('A10').font = boldFont;
        sheet.getCell('A10').alignment = { horizontal: 'right' };
        sheet.getCell('A10').border = borderStyle;
        sheet.getCell('F10').value = { formula: '=F9' };
        sheet.getCell('F10').font = boldFont;
        sheet.getCell('F10').fill = scope2Color;
        sheet.getCell('F10').border = borderStyle;
        sheet.getCell('F10').numFmt = '#,##0.00';

        // Scope 3
        const scope3Data = [
            ['Kapsam 3 (Dolaylı)', 'Hammadde & Ürün Nakliyesi', inputs.logistics, 'ton·km', factors.logistics],
            ['Kapsam 3 (Dolaylı)', 'Personel Servisi & Ulaşım', inputs.commute, 'km', factors.commute],
            ['Kapsam 3 (Dolaylı)', 'Endüstriyel Katı Atık Bertarafı', inputs.waste, 'kg', factors.waste]
        ];

        scope3Data.forEach((row, idx) => {
            const r = 12 + idx;
            sheet.getCell(`A${r}`).value = row[0];
            sheet.getCell(`B${r}`).value = row[1];
            sheet.getCell(`C${r}`).value = row[2];
            sheet.getCell(`D${r}`).value = row[3];
            sheet.getCell(`E${r}`).value = row[4];
            sheet.getCell(`F${r}`).value = { formula: `=C${r}*E${r}/1000` };

            ['A', 'B', 'C', 'D', 'E', 'F'].forEach(col => {
                sheet.getCell(`${col}${r}`).border = borderStyle;
                sheet.getCell(`${col}${r}`).font = regularFont;
                sheet.getCell(`${col}${r}`).fill = scope3Color;
            });
            sheet.getCell(`C${r}`).numFmt = '#,##0';
            sheet.getCell(`E${r}`).numFmt = '0.00';
            sheet.getCell(`F${r}`).numFmt = '#,##0.00';
        });

        sheet.mergeCells('A15:E15');
        sheet.getCell('A15').value = lang === 'TR' ? 'Kapsam 3 Toplamı:' : 'Scope 3 Total:';
        sheet.getCell('A15').font = boldFont;
        sheet.getCell('A15').alignment = { horizontal: 'right' };
        sheet.getCell('A15').border = borderStyle;
        sheet.getCell('F15').value = { formula: '=SUM(F12:F14)' };
        sheet.getCell('F15').font = boldFont;
        sheet.getCell('F15').fill = scope3Color;
        sheet.getCell('F15').border = borderStyle;
        sheet.getCell('F15').numFmt = '#,##0.00';

        // Genel Toplam & KPI'lar
        sheet.mergeCells('A17:E17');
        sheet.getCell('A17').value = lang === 'TR' ? 'GENEL TOPLAM KARBON AYAK İZİ (Scope 1 + 2 + 3):' : 'TOTAL CARBON FOOTPRINT (Scope 1 + 2 + 3):';
        sheet.getCell('A17').font = { name: 'Segoe UI', size: 11, bold: true };
        sheet.getCell('A17').alignment = { horizontal: 'right' };
        sheet.getCell('A17').fill = totalColor;
        sheet.getCell('A17').border = borderStyle;

        sheet.getCell('F17').value = { formula: '=F7+F10+F15' };
        sheet.getCell('F17').font = { name: 'Segoe UI', size: 11, bold: true };
        sheet.getCell('F17').fill = totalColor;
        sheet.getCell('F17').border = borderStyle;
        sheet.getCell('F17').numFmt = '#,##0.00';

        // Yıllık Üretim
        sheet.mergeCells('A19:D19');
        sheet.getCell('A19').value = lang === 'TR' ? 'Yıllık Toplam Üretim Adedi:' : 'Annual Total Production:';
        sheet.getCell('A19').font = boldFont;
        sheet.getCell('A19').border = borderStyle;
        sheet.getCell('E19').value = inputs.production || 0;
        sheet.getCell('E19').font = boldFont;
        sheet.getCell('E19').border = borderStyle;
        sheet.getCell('E19').numFmt = '#,##0';
        sheet.getCell('F19').value = lang === 'TR' ? 'Adet' : 'Pcs';
        sheet.getCell('F19').border = borderStyle;

        // Birim Başına Emisyon (Sıfır bölme korumalı)
        sheet.mergeCells('A20:D20');
        sheet.getCell('A20').value = lang === 'TR' ? 'Birim Ürün Başına Düşen Karbon Ayak İzi:' : 'Carbon Footprint per Unit Product:';
        sheet.getCell('A20').font = boldFont;
        sheet.getCell('A20').border = borderStyle;
        sheet.getCell('E20').value = { formula: '=IF(E19>0, (F17*1000)/E19, 0)' };
        sheet.getCell('E20').font = boldFont;
        sheet.getCell('E20').border = borderStyle;
        sheet.getCell('E20').numFmt = '0.000';
        sheet.getCell('F20').value = 'kg CO₂e / adet';
        sheet.getCell('F20').border = borderStyle;

        // Ağaç Sayısı
        sheet.mergeCells('A21:D21');
        sheet.getCell('A21').value = lang === 'TR' ? 'Emisyon Dengeleme İçin Gerekli Ağaç Sayısı (Yıllık):' : 'Trees Required for Offsetting (Annual):';
        sheet.getCell('A21').font = boldFont;
        sheet.getCell('A21').border = borderStyle;
        sheet.getCell('E21').value = { formula: '=ROUND((F17*1000)/22, 0)' };
        sheet.getCell('E21').font = boldFont;
        sheet.getCell('E21').border = borderStyle;
        sheet.getCell('E21').numFmt = '#,##0';
        sheet.getCell('F21').value = lang === 'TR' ? 'yetişkin ağaç' : 'trees';
        sheet.getCell('F21').border = borderStyle;

        sheet.columns = [
            { width: 22 },
            { width: 36 },
            { width: 16 },
            { width: 12 },
            { width: 25 },
            { width: 24 }
        ];

        await workbook.xlsx.writeFile(filePath);
        return { success: true };
    },

    /**
     * 3. LEAN VSM (DEĞER AKIŞI HARİTALAMA)
     */
    async exportVsmReport(filePath, data, lang) {
        const { workTime, demand, steps } = data;
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Değer Akış Analizi');
        sheet.views = [{ showGridLines: true }];

        const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
        const accentFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEBF1F5' } };
        const orangeFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF2E9' } };
        const cyanFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F7FA' } };

        const headerFont = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        const boldFont = { name: 'Segoe UI', size: 10, bold: true };
        const regularFont = { name: 'Segoe UI', size: 10 };
        const borderStyle = {
            top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
        };

        // Başlık
        sheet.mergeCells('A1:F1');
        const titleCell = sheet.getCell('A1');
        titleCell.value = lang === 'TR' ? 'Lean VSM - Değer Akışı Haritalama Analiz Raporu' : 'Lean VSM - Value Stream Mapping Analysis Report';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F4E79' } };
        sheet.getRow(1).height = 30;

        // Parametreler
        sheet.getCell('A3').value = lang === 'TR' ? '1. Takt Süresi Parametreleri' : '1. Takt Time Parameters';
        sheet.getCell('A3').font = boldFont;

        sheet.getCell('A4').value = lang === 'TR' ? 'Günlük Net Çalışma Süresi (Dakika)' : 'Net Operating Time (Min/Day)';
        sheet.getCell('A4').font = regularFont;
        sheet.getCell('A4').border = borderStyle;
        sheet.getCell('B4').value = workTime;
        sheet.getCell('B4').font = boldFont;
        sheet.getCell('B4').border = borderStyle;

        sheet.getCell('A5').value = lang === 'TR' ? 'Günlük Müşteri Talebi (Adet)' : 'Customer Demand (Units/Day)';
        sheet.getCell('A5').font = regularFont;
        sheet.getCell('A5').border = borderStyle;
        sheet.getCell('B5').value = demand;
        sheet.getCell('B5').font = boldFont;
        sheet.getCell('B5').border = borderStyle;

        sheet.getCell('A6').value = lang === 'TR' ? 'Hesaplanan Takt Süresi (Saniye)' : 'Calculated Takt Time (Seconds)';
        sheet.getCell('A6').font = boldFont;
        sheet.getCell('A6').border = borderStyle;
        sheet.getCell('B6').value = { formula: '=IF(B5>0, (B4*60)/B5, 0)' };
        sheet.getCell('B6').font = boldFont;
        sheet.getCell('B6').border = borderStyle;
        sheet.getCell('B6').numFmt = '0.00';

        // Süreç Akış Tablosu
        sheet.getCell('A9').value = lang === 'TR' ? '2. Süreç Akış Değerleri ve Katma Değer Analizi' : '2. Process Flow & Value-Added Analysis';
        sheet.getCell('A9').font = boldFont;

        const headers = lang === 'TR'
            ? ['Sıra No', 'Adım Tipi', 'Adım Adı', 'Girdi Değeri', 'VA Süresi (sn)', 'NVA Süresi (sn)']
            : ['No', 'Step Type', 'Step Name', 'Input Value', 'VA Time (s)', 'NVA Time (s)'];
        headers.forEach((h, idx) => {
            const cell = sheet.getCell(10, idx + 1);
            cell.value = h;
            cell.font = headerFont;
            cell.fill = headerFill;
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = borderStyle;
        });
        sheet.getRow(10).height = 24;

        const startRow = 11;
        steps.forEach((step, idx) => {
            const rNum = startRow + idx;
            const isProcess = step.type === 'process';

            sheet.getCell(rNum, 1).value = idx + 1;
            sheet.getCell(rNum, 1).alignment = { horizontal: 'center' };
            sheet.getCell(rNum, 1).border = borderStyle;

            sheet.getCell(rNum, 2).value = isProcess ? (lang === 'TR' ? 'Proses (C/T)' : 'Process (C/T)') : (lang === 'TR' ? 'Envanter (Stok)' : 'Inventory');
            sheet.getCell(rNum, 2).alignment = { horizontal: 'center' };
            sheet.getCell(rNum, 2).fill = isProcess ? cyanFill : orangeFill;
            sheet.getCell(rNum, 2).border = borderStyle;
            sheet.getCell(rNum, 2).font = boldFont;

            sheet.getCell(rNum, 3).value = step.name;
            sheet.getCell(rNum, 3).border = borderStyle;

            sheet.getCell(rNum, 4).value = step.value;
            sheet.getCell(rNum, 4).numFmt = '#,##0';
            sheet.getCell(rNum, 4).border = borderStyle;

            if (isProcess) {
                sheet.getCell(rNum, 5).value = { formula: `=D${rNum}` };
            } else {
                sheet.getCell(rNum, 5).value = 0;
            }
            sheet.getCell(rNum, 5).border = borderStyle;
            sheet.getCell(rNum, 5).numFmt = '#,##0.0';

            if (!isProcess) {
                sheet.getCell(rNum, 6).value = { formula: `=IF($B$5>0, (D${rNum}/$B$5)*($B$4*60), 0)` };
            } else {
                sheet.getCell(rNum, 6).value = 0;
            }
            sheet.getCell(rNum, 6).border = borderStyle;
            sheet.getCell(rNum, 6).numFmt = '#,##0.0';
        });

        // Toplamlar
        const totalRow = startRow + (steps.length > 0 ? steps.length : 1);
        sheet.getCell(totalRow, 1).value = lang === 'TR' ? 'TOPLAM' : 'TOTAL';
        sheet.getCell(totalRow, 1).font = boldFont;
        sheet.getCell(totalRow, 1).alignment = { horizontal: 'center' };
        sheet.getCell(totalRow, 1).border = borderStyle;
        sheet.getCell(totalRow, 1).fill = accentFill;

        sheet.mergeCells(`A${totalRow}:D${totalRow}`);

        const lastDataRow = steps.length > 0 ? totalRow - 1 : startRow;
        sheet.getCell(totalRow, 5).value = { formula: `=SUM(E11:E${lastDataRow})` };
        sheet.getCell(totalRow, 5).font = boldFont;
        sheet.getCell(totalRow, 5).border = borderStyle;
        sheet.getCell(totalRow, 5).fill = accentFill;
        sheet.getCell(totalRow, 5).numFmt = '#,##0.0';

        sheet.getCell(totalRow, 6).value = { formula: `=SUM(F11:F${lastDataRow})` };
        sheet.getCell(totalRow, 6).font = boldFont;
        sheet.getCell(totalRow, 6).border = borderStyle;
        sheet.getCell(totalRow, 6).fill = accentFill;
        sheet.getCell(totalRow, 6).numFmt = '#,##0.0';

        // KPI'lar
        const kpiStartRow = totalRow + 3;
        sheet.getCell(kpiStartRow, 1).value = lang === 'TR' ? '3. Değer Akışı Performans Özet Tablosu' : '3. Value Stream Performance Summary';
        sheet.getCell(kpiStartRow, 1).font = boldFont;

        sheet.getCell(kpiStartRow + 1, 1).value = lang === 'TR' ? 'Toplam Değer Katan Süre (VA)' : 'Total Value Added Time (VA)';
        sheet.getCell(kpiStartRow + 1, 1).border = borderStyle;
        sheet.getCell(kpiStartRow + 1, 2).value = { formula: `=E${totalRow}` };
        sheet.getCell(kpiStartRow + 1, 2).border = borderStyle;
        sheet.getCell(kpiStartRow + 1, 2).font = boldFont;
        sheet.getCell(kpiStartRow + 1, 2).numFmt = '#,##0.0 "saniye"';

        sheet.getCell(kpiStartRow + 2, 1).value = lang === 'TR' ? 'Toplam Değer Katmayan Süre (NVA)' : 'Total Non-Value Added Time (NVA)';
        sheet.getCell(kpiStartRow + 2, 1).border = borderStyle;
        sheet.getCell(kpiStartRow + 2, 2).value = { formula: `=F${totalRow}` };
        sheet.getCell(kpiStartRow + 2, 2).border = borderStyle;
        sheet.getCell(kpiStartRow + 2, 2).font = boldFont;
        sheet.getCell(kpiStartRow + 2, 2).numFmt = '#,##0.0 "saniye"';

        sheet.getCell(kpiStartRow + 3, 1).value = lang === 'TR' ? 'Proses Lider Süresi (PLT)' : 'Process Lead Time (PLT)';
        sheet.getCell(kpiStartRow + 3, 1).border = borderStyle;
        sheet.getCell(kpiStartRow + 3, 2).value = { formula: `=B${kpiStartRow + 1}+B${kpiStartRow + 2}` };
        sheet.getCell(kpiStartRow + 3, 2).border = borderStyle;
        sheet.getCell(kpiStartRow + 3, 2).font = boldFont;
        sheet.getCell(kpiStartRow + 3, 2).numFmt = '#,##0.0 "saniye"';

        sheet.getCell(kpiStartRow + 4, 1).value = lang === 'TR' ? 'Proses Lider Süresi (Gün)' : 'Process Lead Time (Days)';
        sheet.getCell(kpiStartRow + 4, 1).border = borderStyle;
        sheet.getCell(kpiStartRow + 4, 2).value = { formula: `=IF($B$4>0, B${kpiStartRow + 3}/($B$4*60), 0)` };
        sheet.getCell(kpiStartRow + 4, 2).border = borderStyle;
        sheet.getCell(kpiStartRow + 4, 2).font = boldFont;
        sheet.getCell(kpiStartRow + 4, 2).numFmt = '0.00 "gün"';

        sheet.getCell(kpiStartRow + 5, 1).value = lang === 'TR' ? 'Süreç Döngü Verimliliği (PCE %)' : 'Process Cycle Efficiency (PCE %)';
        sheet.getCell(kpiStartRow + 5, 1).border = borderStyle;
        sheet.getCell(kpiStartRow + 5, 1).font = boldFont;
        sheet.getCell(kpiStartRow + 5, 2).value = { formula: `=IF(B${kpiStartRow + 3}>0, B${kpiStartRow + 1}/B${kpiStartRow + 3}, 0)` };
        sheet.getCell(kpiStartRow + 5, 2).border = borderStyle;
        sheet.getCell(kpiStartRow + 5, 2).font = boldFont;
        sheet.getCell(kpiStartRow + 5, 2).numFmt = '0.00%';

        sheet.columns = [
            { width: 32 },
            { width: 20 },
            { width: 26 },
            { width: 16 },
            { width: 16 },
            { width: 18 }
        ];

        await workbook.xlsx.writeFile(filePath);
        return { success: true };
    },

    /**
     * 4. KAIZEN A3 PROBLEM ÇÖZME
     */
    async exportKaizenA3Report(filePath, data, lang) {
        const { meta, fiveWhys, causes, categories, actions } = data;
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Kaizen A3 Raporu');
        sheet.views = [{ showGridLines: true }];

        const navyHeader = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
        const subHeader = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } };
        const softBlue = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDF2F8' } };
        const alertRed = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE4D6' } };
        const greenDone = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };

        const whiteBold = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        const titleFont = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
        const boldFont = { name: 'Segoe UI', size: 10, bold: true };
        const regularFont = { name: 'Segoe UI', size: 10 };

        const borderStyle = {
            top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
            right: { style: 'thin', color: { argb: 'FFBFBFBF' } }
        };

        // Başlık
        sheet.mergeCells('A1:G1');
        const titleCell = sheet.getCell('A1');
        titleCell.value = lang === 'TR' ? 'KAIZEN A3 PROBLEM ÇÖZME RAPORU' : 'KAIZEN A3 PROBLEM SOLVING REPORT';
        titleCell.font = titleFont;
        titleCell.fill = navyHeader;
        titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
        sheet.getRow(1).height = 32;

        // Meta
        sheet.getCell('A2').value = lang === 'TR' ? 'Departman / Hat:' : 'Department / Line:';
        sheet.getCell('A2').font = boldFont;
        sheet.getCell('B2').value = meta.dept || '';
        sheet.getCell('B2').font = regularFont;

        sheet.getCell('D2').value = lang === 'TR' ? 'Lider / Ekip:' : 'Leader / Team:';
        sheet.getCell('D2').font = boldFont;
        sheet.getCell('E2').value = meta.leader || '';
        sheet.getCell('E2').font = regularFont;

        sheet.getCell('F2').value = lang === 'TR' ? 'Tarih:' : 'Date:';
        sheet.getCell('F2').font = boldFont;
        sheet.getCell('G2').value = new Date().toLocaleDateString(lang === 'TR' ? 'tr-TR' : 'en-US');
        sheet.getCell('G2').font = regularFont;

        // Bölüm 1
        sheet.mergeCells('A4:G4');
        const sec1 = sheet.getCell('A4');
        sec1.value = lang === 'TR' ? '1. PROBLEM TANIMI & MEVCUT DURUM' : '1. PROBLEM STATEMENT & CURRENT STATE';
        sec1.font = whiteBold;
        sec1.fill = subHeader;

        sheet.mergeCells('A5:G5');
        sheet.getCell('A5').value = `${lang === 'TR' ? 'Problem İfadesi' : 'Problem Statement'}: ${meta.problem || ''}`;
        sheet.getCell('A5').font = regularFont;
        sheet.getCell('A5').fill = alertRed;
        sheet.getCell('A5').alignment = { wrapText: true, vertical: 'middle' };
        sheet.getRow(5).height = 28;

        sheet.mergeCells('A6:G6');
        sheet.getCell('A6').value = `${lang === 'TR' ? 'Hedef / Kapsam' : 'Target / Scope'}: ${meta.target || ''}`;
        sheet.getCell('A6').font = boldFont;
        sheet.getCell('A6').fill = softBlue;
        sheet.getCell('A6').alignment = { wrapText: true, vertical: 'middle' };
        sheet.getRow(6).height = 24;

        // Bölüm 2: 5 Whys
        sheet.mergeCells('A8:G8');
        const sec2 = sheet.getCell('A8');
        sec2.value = lang === 'TR' ? '2. 5 NEDEN (5-WHYS) KÖK NEDEN ANALİZİ' : '2. 5-WHYS ROOT CAUSE ANALYSIS';
        sec2.font = whiteBold;
        sec2.fill = subHeader;

        (fiveWhys || []).forEach((why, idx) => {
            const r = 9 + idx;
            sheet.getCell(`A${r}`).value = `${idx + 1}. Neden (Why ${idx + 1}):`;
            sheet.getCell(`A${r}`).font = boldFont;
            sheet.getCell(`A${r}`).border = borderStyle;

            sheet.mergeCells(`B${r}:G${r}`);
            const wCell = sheet.getCell(`B${r}`);
            wCell.value = why;
            wCell.font = idx === 4 ? boldFont : regularFont;
            wCell.border = borderStyle;
            if (idx === 4) wCell.fill = alertRed;
        });

        // Bölüm 3: 6M Ishikawa
        sheet.mergeCells('A15:G15');
        const sec3 = sheet.getCell('A15');
        sec3.value = lang === 'TR' ? '3. 6M BALIK KILÇIĞI (ISHIKAWA) FAKTÖR DAĞILIMI' : '3. 6M ISHIKAWA CAUSE BREAKDOWN';
        sec3.font = whiteBold;
        sec3.fill = subHeader;

        sheet.getCell('A16').value = lang === 'TR' ? 'Kategori (6M)' : 'Category (6M)';
        sheet.getCell('A16').font = boldFont;
        sheet.getCell('A16').fill = softBlue;
        sheet.getCell('A16').border = borderStyle;

        sheet.mergeCells('B16:G16');
        sheet.getCell('B16').value = lang === 'TR' ? 'Tespit Edilen Kök Neden / Faktör' : 'Identified Root Cause';
        sheet.getCell('B16').font = boldFont;
        sheet.getCell('B16').fill = softBlue;
        sheet.getCell('B16').border = borderStyle;

        let causeRow = 17;
        (causes || []).forEach(cause => {
            const catInfo = (categories && categories[cause.category]) || { nameTR: cause.category, nameEN: cause.category };
            sheet.getCell(`A${causeRow}`).value = lang === 'TR' ? catInfo.nameTR : catInfo.nameEN;
            sheet.getCell(`A${causeRow}`).font = boldFont;
            sheet.getCell(`A${causeRow}`).border = borderStyle;

            sheet.mergeCells(`B${causeRow}:G${causeRow}`);
            sheet.getCell(`B${causeRow}`).value = cause.text;
            sheet.getCell(`B${causeRow}`).font = regularFont;
            sheet.getCell(`B${causeRow}`).border = borderStyle;
            causeRow++;
        });

        // Bölüm 4: 5W1H Aksiyon Planı
        const actionHeaderRow = causeRow + 1;
        sheet.mergeCells(`A${actionHeaderRow}:G${actionHeaderRow}`);
        const sec4 = sheet.getCell(`A${actionHeaderRow}`);
        sec4.value = lang === 'TR' ? '4. 5W1H KARŞI ÖNLEMLER & AKSİYON PLANI' : '4. 5W1H COUNTERMEASURES & ACTION PLAN';
        sec4.font = whiteBold;
        sec4.fill = subHeader;

        const actColRow = actionHeaderRow + 1;
        sheet.getCell(`A${actColRow}`).value = 'No';
        sheet.mergeCells(`B${actColRow}:D${actColRow}`);
        sheet.getCell(`B${actColRow}`).value = lang === 'TR' ? 'Aksiyon (Ne Yapılacak)' : 'Action (What)';
        sheet.getCell(`E${actColRow}`).value = lang === 'TR' ? 'Sorumlu (Kim)' : 'Owner (Who)';
        sheet.getCell(`F${actColRow}`).value = lang === 'TR' ? 'Termin' : 'Due Date';
        sheet.getCell(`G${actColRow}`).value = lang === 'TR' ? 'Durum' : 'Status';

        ['A', 'B', 'E', 'F', 'G'].forEach(col => {
            sheet.getCell(`${col}${actColRow}`).font = boldFont;
            sheet.getCell(`${col}${actColRow}`).fill = softBlue;
            sheet.getCell(`${col}${actColRow}`).border = borderStyle;
            sheet.getCell(`${col}${actColRow}`).alignment = { horizontal: 'center' };
        });

        let currActRow = actColRow + 1;
        const acts = actions || [];
        acts.forEach((act, idx) => {
            sheet.getCell(`A${currActRow}`).value = idx + 1;
            sheet.getCell(`A${currActRow}`).alignment = { horizontal: 'center' };
            sheet.getCell(`A${currActRow}`).border = borderStyle;

            sheet.mergeCells(`B${currActRow}:D${currActRow}`);
            sheet.getCell(`B${currActRow}`).value = act.task;
            sheet.getCell(`B${currActRow}`).font = regularFont;
            sheet.getCell(`B${currActRow}`).border = borderStyle;

            sheet.getCell(`E${currActRow}`).value = act.who;
            sheet.getCell(`E${currActRow}`).border = borderStyle;

            sheet.getCell(`F${currActRow}`).value = act.when;
            sheet.getCell(`F${currActRow}`).alignment = { horizontal: 'center' };
            sheet.getCell(`F${currActRow}`).border = borderStyle;

            const statusLabel = act.status === 'done' 
                ? (lang === 'TR' ? 'Tamamlandı' : 'Completed') 
                : (act.status === 'in_progress' ? (lang === 'TR' ? 'Devam Ediyor' : 'In Progress') : (lang === 'TR' ? 'Yapılacak' : 'To Do'));
            sheet.getCell(`G${currActRow}`).value = statusLabel;
            sheet.getCell(`G${currActRow}`).alignment = { horizontal: 'center' };
            sheet.getCell(`G${currActRow}`).border = borderStyle;
            sheet.getCell(`G${currActRow}`).font = boldFont;
            if (act.status === 'done') {
                sheet.getCell(`G${currActRow}`).fill = greenDone;
            }
            currActRow++;
        });

        // Bölüm 5: KPI Özeti
        const kpiRow = (acts.length > 0 ? currActRow : actColRow + 2) + 1;
        sheet.mergeCells(`A${kpiRow}:G${kpiRow}`);
        sheet.getCell(`A${kpiRow}`).value = lang === 'TR' ? '5. TAKİP, DOĞRULAMA & STANDARTLAŞTIRMA' : '5. FOLLOW-UP, VERIFICATION & STANDARDIZATION';
        sheet.getCell(`A${kpiRow}`).font = whiteBold;
        sheet.getCell(`A${kpiRow}`).fill = subHeader;

        sheet.mergeCells(`A${kpiRow + 1}:C${kpiRow + 1}`);
        sheet.getCell(`A${kpiRow + 1}`).value = lang === 'TR' ? 'Toplam Aksiyon Sayısı:' : 'Total Action Count:';
        sheet.getCell(`A${kpiRow + 1}`).font = boldFont;
        sheet.getCell(`A${kpiRow + 1}`).border = borderStyle;

        if (acts.length > 0) {
            sheet.getCell(`D${kpiRow + 1}`).value = { formula: `=COUNTA(A${actColRow + 1}:A${currActRow - 1})` };
        } else {
            sheet.getCell(`D${kpiRow + 1}`).value = 0;
        }
        sheet.getCell(`D${kpiRow + 1}`).font = boldFont;
        sheet.getCell(`D${kpiRow + 1}`).border = borderStyle;

        sheet.mergeCells(`E${kpiRow + 1}:F${kpiRow + 1}`);
        sheet.getCell(`E${kpiRow + 1}`).value = lang === 'TR' ? 'Tamamlanma Oranı:' : 'Completion Rate:';
        sheet.getCell(`E${kpiRow + 1}`).font = boldFont;
        sheet.getCell(`E${kpiRow + 1}`).border = borderStyle;

        if (acts.length > 0) {
            const completedWord = lang === 'TR' ? 'Tamamlandı' : 'Completed';
            sheet.getCell(`G${kpiRow + 1}`).value = { formula: `=COUNTIF(G${actColRow + 1}:G${currActRow - 1}, "${completedWord}") / MAX(1, D${kpiRow + 1})` };
        } else {
            sheet.getCell(`G${kpiRow + 1}`).value = 0;
        }
        sheet.getCell(`G${kpiRow + 1}`).font = boldFont;
        sheet.getCell(`G${kpiRow + 1}`).border = borderStyle;
        sheet.getCell(`G${kpiRow + 1}`).numFmt = '0.0%';

        sheet.columns = [
            { width: 16 },
            { width: 24 },
            { width: 18 },
            { width: 18 },
            { width: 18 },
            { width: 14 },
            { width: 16 }
        ];

        await workbook.xlsx.writeFile(filePath);
        return { success: true };
    },

    /**
     * 5. KARAR SİHİRBAZI (AHP & TOPSIS)
     */
    async exportDecisionReport(filePath, data, lang) {
        const { criteria, alternatives, ahpMatrix, ahpWeights, cr, topsisScores } = data;
        const workbook = new ExcelJS.Workbook();

        const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
        const accentFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEBF1F5' } };
        const headerFont = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        const boldFont = { name: 'Segoe UI', size: 10, bold: true };
        const borderStyle = {
            top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
            right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
        };

        // --- SAYFA 1: AHP ---
        const ahpSheet = workbook.addWorksheet('AHP Analizi');
        ahpSheet.views = [{ showGridLines: true }];

        const n = criteria.length;
        const endColLetter = getExcelColumnName(Math.max(5, n + 2));
        ahpSheet.mergeCells(`A1:${endColLetter}1`);
        const titleCell = ahpSheet.getCell('A1');
        titleCell.value = lang === 'TR' ? 'AHP Kriter Ağırlıklandırma Matrisi' : 'AHP Criteria Weighting Matrix';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F4E79' } };
        ahpSheet.getRow(1).height = 30;

        // Başlıklar
        ahpSheet.getCell('A3').value = lang === 'TR' ? 'Kriter Adı' : 'Criterion';
        ahpSheet.getCell('A3').font = headerFont;
        ahpSheet.getCell('A3').fill = headerFill;
        ahpSheet.getCell('A3').border = borderStyle;

        for (let j = 0; j < n; j++) {
            const colLetter = getExcelColumnName(2 + j);
            const cell = ahpSheet.getCell(`${colLetter}3`);
            cell.value = criteria[j].name;
            cell.font = headerFont;
            cell.fill = headerFill;
            cell.alignment = { horizontal: 'center' };
            cell.border = borderStyle;
        }

        const weightColLetter = getExcelColumnName(2 + n);
        const weightHeaderCell = ahpSheet.getCell(`${weightColLetter}3`);
        weightHeaderCell.value = lang === 'TR' ? 'Öncelik Ağırlığı (w)' : 'Priority Weight (w)';
        weightHeaderCell.font = headerFont;
        weightHeaderCell.fill = headerFill;
        weightHeaderCell.border = borderStyle;

        // Matris Değerleri
        for (let i = 0; i < n; i++) {
            const r = 4 + i;
            const rowHeader = ahpSheet.getCell(`A${r}`);
            rowHeader.value = criteria[i].name;
            rowHeader.font = boldFont;
            rowHeader.border = borderStyle;

            for (let j = 0; j < n; j++) {
                const colLetter = getExcelColumnName(2 + j);
                const cell = ahpSheet.getCell(`${colLetter}${r}`);
                cell.value = (ahpMatrix && ahpMatrix[i] && ahpMatrix[i][j]) ? ahpMatrix[i][j] : (i === j ? 1 : 1);
                cell.border = borderStyle;
                cell.numFmt = '0.000';
            }

            const wCell = ahpSheet.getCell(`${weightColLetter}${r}`);
            wCell.value = (ahpWeights && ahpWeights[i] !== undefined) ? ahpWeights[i] : (1 / n);
            wCell.font = boldFont;
            wCell.border = borderStyle;
            wCell.numFmt = '0.0000';
            wCell.fill = accentFill;
        }

        // CR Bilgisi
        const crRow = 4 + n + 1;
        ahpSheet.getCell(`A${crRow}`).value = lang === 'TR' ? 'Tutarlılık Oranı (CR):' : 'Consistency Ratio (CR):';
        ahpSheet.getCell(`A${crRow}`).font = boldFont;
        ahpSheet.getCell(`B${crRow}`).value = cr !== undefined ? cr : 0.05;
        ahpSheet.getCell(`B${crRow}`).font = boldFont;
        ahpSheet.getCell(`B${crRow}`).numFmt = '0.0000';

        // --- SAYFA 2: TOPSIS ---
        const topsisSheet = workbook.addWorksheet('TOPSIS Sıralaması');
        topsisSheet.views = [{ showGridLines: true }];

        const m = alternatives.length;
        const totalTopsisCols = 2 + (n * 2) + 3;
        const topsisEndColLetter = getExcelColumnName(totalTopsisCols);

        topsisSheet.mergeCells(`A1:${topsisEndColLetter}1`);
        const tTitle = topsisSheet.getCell('A1');
        tTitle.value = lang === 'TR' ? 'TOPSIS Çok Kriterli Alternatif Değerlendirme ve Sıralama' : 'TOPSIS Multi-Criteria Ranking Report';
        tTitle.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F4E79' } };
        topsisSheet.getRow(1).height = 30;

        // Alternatif ve Kriterler
        topsisSheet.getCell('A5').value = lang === 'TR' ? 'Alternatifler' : 'Alternatives';
        topsisSheet.getCell('A5').font = headerFont;
        topsisSheet.getCell('A5').fill = headerFill;
        topsisSheet.getCell('A5').border = borderStyle;

        for (let j = 0; j < n; j++) {
            const colLetter = getExcelColumnName(2 + j);
            const cell = topsisSheet.getCell(`${colLetter}5`);
            cell.value = criteria[j].name;
            cell.font = headerFont;
            cell.fill = headerFill;
            cell.alignment = { horizontal: 'center' };
            cell.border = borderStyle;
        }

        // Skor ve Sıralama
        const scoreColLetter = getExcelColumnName(2 + n);
        const rankColLetter = getExcelColumnName(3 + n);

        topsisSheet.getCell(`${scoreColLetter}5`).value = lang === 'TR' ? 'Yakınlık Skoru (C*)' : 'Proximity Score (C*)';
        topsisSheet.getCell(`${scoreColLetter}5`).font = headerFont;
        topsisSheet.getCell(`${scoreColLetter}5`).fill = headerFill;
        topsisSheet.getCell(`${scoreColLetter}5`).border = borderStyle;

        topsisSheet.getCell(`${rankColLetter}5`).value = lang === 'TR' ? 'Sıralama (Rank)' : 'Rank';
        topsisSheet.getCell(`${rankColLetter}5`).font = headerFont;
        topsisSheet.getCell(`${rankColLetter}5`).fill = headerFill;
        topsisSheet.getCell(`${rankColLetter}5`).border = borderStyle;

        for (let i = 0; i < m; i++) {
            const r = 6 + i;
            const altCell = topsisSheet.getCell(`A${r}`);
            altCell.value = alternatives[i].name;
            altCell.font = boldFont;
            altCell.border = borderStyle;

            for (let j = 0; j < n; j++) {
                const colLetter = getExcelColumnName(2 + j);
                const cell = topsisSheet.getCell(`${colLetter}${r}`);
                cell.value = (alternatives[i].scores && alternatives[i].scores[criteria[j].id] !== undefined)
                    ? Number(alternatives[i].scores[criteria[j].id])
                    : 50;
                cell.border = borderStyle;
                cell.numFmt = '0.00';
            }

            const cStar = topsisScores && topsisScores[i] !== undefined ? topsisScores[i].score : 0.5;
            const sCell = topsisSheet.getCell(`${scoreColLetter}${r}`);
            sCell.value = cStar;
            sCell.font = boldFont;
            sCell.border = borderStyle;
            sCell.numFmt = '0.0000';
            sCell.fill = accentFill;

            const rCell = topsisSheet.getCell(`${rankColLetter}${r}`);
            rCell.value = { formula: `=RANK(${scoreColLetter}${r}, ${scoreColLetter}$6:${scoreColLetter}$${5 + m})` };
            rCell.font = boldFont;
            rCell.border = borderStyle;
            rCell.alignment = { horizontal: 'center' };
        }

        ahpSheet.columns.forEach(col => { col.width = 18; });
        topsisSheet.columns.forEach(col => { col.width = 18; });

        await workbook.xlsx.writeFile(filePath);
        return { success: true };
    }
};

module.exports = ExcelExportService;
