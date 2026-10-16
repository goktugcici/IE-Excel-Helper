const {
    ExcelJS,
    headerFill,
    headerFont,
    summaryFill,
    summaryFont,
    defaultFont,
    borderThin,
    doubleBottomBorder,
    applySheetStyles,
    autoFitWidths
} = require('./base');

module.exports = async (filePath) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Proses Yetenek Analizi');
    
    ws.views = [{ showGridLines: true }];

    // Başlık
    ws.mergeCells('A1:G1');
    const tCell = ws.getCell('A1');
    tCell.value = 'PROSES YETENEK VE ALTI SİGMA ANALİZ RAPORU (Cp / Cpk)';
    tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
    tCell.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 40;

    // Şablon Bilgileri
    ws.getCell('A2').value = 'Müşteri / Süreç:';
    ws.getCell('A2').font = { name: 'Segoe UI', size: 10, bold: true };
    ws.getCell('B2').value = 'CNC Delik Çapı Tolerans Kontrolü';
    
    ws.getCell('A3').value = 'Tarih:';
    ws.getCell('A3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws.getCell('B3').value = new Date();
    ws.getCell('B3').numFmt = 'yyyy-mm-dd';

    // Spesifikasyon Limitleri ve İstatistikler
    ws.getCell('D2').value = 'Alt Tolerans Limiti (LSL):';
    ws.getCell('D2').font = { name: 'Segoe UI', size: 10, bold: true };
    ws.getCell('E2').value = 9.80; // Örnek Alt Limit
    ws.getCell('E2').numFmt = '0.00';

    ws.getCell('D3').value = 'Üst Tolerans Limiti (USL):';
    ws.getCell('D3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws.getCell('E3').value = 10.20; // Örnek Üst Limit
    ws.getCell('E3').numFmt = '0.00';

    ws.getCell('D4').value = 'Hedef Değer (Target):';
    ws.getCell('D4').font = { name: 'Segoe UI', size: 10, bold: true };
    ws.getCell('E4').value = 10.00; // Örnek Hedef
    ws.getCell('E4').numFmt = '0.00';

    // Başlık Tablosu
    const sectionFill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF366092' }
    };
    
    // KPI Özet Bölümü
    ws.mergeCells('D6:G6');
    const kpiHeader = ws.getCell('D6');
    kpiHeader.value = 'HESAPLANAN PROSES KPI VE YETENEK İNDEKSLERİ';
    kpiHeader.font = headerFont;
    kpiHeader.fill = sectionFill;
    kpiHeader.alignment = { horizontal: 'center' };
    ws.getRow(6).height = 25;

    // KPI Satırları
    const kpiLabels = [
        ['Ortalama (Mean)', '=AVERAGE(B7:B56)', '0.0000'],
        ['Standart Sapma (Std Dev)', '=STDEV.S(B7:B56)', '0.0000'],
        ['Cp İndeksi (Yayılım Yeteneği)', '=(E3-E2)/(6*E7)', '0.00'],
        ['Cpk İndeksi (Merkezleme Yeteneği)', '=MIN((E3-E6)/(3*E7), (E6-E2)/(3*E7))', '0.00'],
        ['Z-Skoru (Proses Sigma)', '=MIN(E3-E6, E6-E2)/E7', '0.00'],
        ['PPM Hata Oranı (Milyonda)', '=(1-NORM.S.DIST(E10, TRUE))*1000000', '#,##0'],
        ['Sigma Seviyesi (Shift Dahil)', '=E10+1.5', '0.00'],
        ['Yeterlilik Durumu', '=IF(E9>=1.33, "Yeterli (Yeşil)", IF(E9>=1, "Sınırda (Sarı)", "Yetersiz (Kırmızı)"))', '@']
    ];

    kpiLabels.forEach((kpi, idx) => {
        const row = 7 + idx;
        ws.getCell(`D${row}`).value = kpi[0];
        ws.getCell(`D${row}`).font = { name: 'Segoe UI', size: 10, bold: true };
        ws.getCell(`E${row}`).value = { formula: kpi[1].replace(/E6/g, `E7`).replace(/E7/g, `E8`).replace(/E3/g, `E3`).replace(/E2/g, `E2`).replace(/E10/g, `E11`).replace(/E9/g, `E10`) }; // Dynamic cell reference mapping
        ws.getCell(`E${row}`).numFmt = kpi[2];
        ws.getCell(`E${row}`).font = { name: 'Segoe UI', size: 10, bold: true };
        if (kpi[0] === 'Yeterlilik Durumu') {
            ws.getCell(`E${row}`).alignment = { horizontal: 'center' };
        }
    });

    // Ham Veri Bölümü
    ws.getCell('A6').value = 'Gözlem No';
    ws.getCell('B6').value = 'Ölçüm Değeri (mm)';
    ws.getRow(6).getCell(1).fill = headerFill;
    ws.getRow(6).getCell(1).font = headerFont;
    ws.getRow(6).getCell(2).fill = headerFill;
    ws.getRow(6).getCell(2).font = headerFont;
    ws.getRow(6).getCell(1).alignment = { horizontal: 'center' };
    ws.getRow(6).getCell(2).alignment = { horizontal: 'center' };

    // 50 Adet Örnek Veri Yükle (Normal dağılmış rasgele benzeri veriler)
    const sampleData = [
        10.02, 10.05, 9.98, 10.01, 10.04, 9.97, 10.03, 10.06, 9.99, 10.02,
        10.01, 10.03, 9.96, 10.02, 10.05, 9.98, 10.04, 10.07, 10.00, 10.03,
        9.99, 10.01, 9.94, 10.00, 10.03, 9.97, 10.02, 10.05, 9.98, 10.01,
        10.03, 10.06, 9.99, 10.02, 10.05, 9.98, 10.04, 10.07, 10.00, 10.03,
        10.00, 10.02, 9.95, 10.01, 10.04, 9.97, 10.03, 10.06, 9.99, 10.02
    ];

    for (let i = 0; i < 50; i++) {
        const row = 7 + i;
        ws.getCell(`A${row}`).value = i + 1;
        ws.getCell(`A${row}`).alignment = { horizontal: 'center' };
        ws.getCell(`B${row}`).value = sampleData[i];
        ws.getCell(`B${row}`).numFmt = '0.00';
    }

    // Stil ve Kenarlıklar Uygula
    applySheetStyles(ws);

    // Kriter hücre referanslarını elle düzeltelim (D7-D14 ve E7-E14)
    ws.getCell('E7').value = { formula: 'AVERAGE(B7:B56)' };
    ws.getCell('E8').value = { formula: 'STDEV.S(B7:B56)' };
    ws.getCell('E9').value = { formula: '(E3-E2)/(6*E8)' };
    ws.getCell('E10').value = { formula: 'MIN((E3-E7)/(3*E8), (E7-E2)/(3*E8))' };
    ws.getCell('E11').value = { formula: 'MIN(E3-E7, E7-E2)/E8' };
    ws.getCell('E12').value = { formula: '(1-NORM.S.DIST(E11, TRUE))*1000000' };
    ws.getCell('E13').value = { formula: 'E11+1.5' };
    ws.getCell('E14').value = { formula: 'IF(E10>=1.33, "Yeterli (Yeşil)", IF(E10>=1, "Sınırda (Sarı)", "Yetersiz (Kırmızı)"))' };

    // Formatları ayarla
    for (let r = 7; r <= 14; r++) {
        ws.getCell(`D${r}`).fill = summaryFill;
        ws.getCell(`E${r}`).fill = summaryFill;
    }

    autoFitWidths(ws);
    
    // Genişlik ince ayarı
    ws.getColumn(1).width = 12;
    ws.getColumn(2).width = 18;
    ws.getColumn(3).width = 5;
    ws.getColumn(4).width = 32;
    ws.getColumn(5).width = 24;

    await wb.xlsx.writeFile(filePath);
};
