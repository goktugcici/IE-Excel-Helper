const {
    ExcelJS,
    headerFill,
    headerFont,
    headerFillDark,
    headerFillTeal,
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
        
        // SHEET 1: Video Analizi
        const ws1 = wb.addWorksheet('SMED Video ve Ayar Analizi');
        ws1.mergeCells('A1:H1');
        const t1 = ws1.getCell('A1');
        t1.value = 'SMED (TEK DAKİKADA KALIP DEĞİŞİMİ) AYAR ADIMLARI VE İYİLEŞTİRME ANALİZİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers = [
            'Adım No', 'İşlem Açıklaması', 'Mevcut Tip (İçsel/Dışsal)', 'Mevcut Süre (Saniye)', 
            'Hedef Tip (İçsel/Dışsal/Elendi)', 'Hedef Süre (Saniye)', 'İyileşme Oranı %', 'İyileşme Durumu'
        ];
        ws1.addRow(headers);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            [1, 'Makinayı durdur ve koruyucu kapakları sök', 'İçsel', 240, 'İçsel', 90],
            [2, 'Yeni kalıbı depodan forklift ile getir', 'İçsel', 480, 'Dışsal', 0],
            [3, 'Eski kalıbın sabitleme cıvatalarını gevşet ve sök', 'İçsel', 360, 'İçsel', 120],
            [4, 'Eski kalıbı vinç ile kaldır ve yere koy', 'İçsel', 300, 'İçsel', 180],
            [5, 'Yeni kalıp yüksekliğini ayarla ve temizle', 'İçsel', 420, 'Dışsal', 90],
            [6, 'Yeni kalıbı tablaya yerleştir ve cıvataları sık', 'İçsel', 540, 'İçsel', 150],
            [7, 'Isıtma hortumlarını bağla', 'İçsel', 180, 'İçsel', 60],
            [8, 'Hava ve soğutma suyu bağlantılarını yap', 'İçsel', 150, 'Dışsal', 0],
            [9, 'İlk numune basımı ve ölçüm kontrolü', 'İçsel', 900, 'Dışsal', 300],
            [10, 'Kapakları kapat ve üretimi başlat', 'İçsel', 120, 'İçsel', 60]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=IF(D${rowNum}>0, (D${rowNum}-F${rowNum})/D${rowNum}, 0)` },
                { formula: `=IF(E${rowNum}<>C${rowNum}, "DIŞSALLAŞTIRILDI / ELENDİ", IF(F${rowNum}<D${rowNum}, "HIZLANDIRILDI", "İYİLEŞME YOK"))` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).alignment = { horizontal: 'center' };
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).alignment = { horizontal: 'center' };
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '0.0%';
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(8).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 13;
        ws1.addRow([
            'Toplam Süreler (sn)', '', '', 
            { formula: `=SUM(D3:D12)` }, '',
            { formula: `=SUM(F3:F12)` },
            { formula: `=IF(D13>0, (D13-F13)/D13, 0)` }, ''
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 4 || colIdx === 6) cell.numFmt = '#,##0';
            if (colIdx === 7) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: KPI Raporu
        const ws2 = wb.addWorksheet('SMED KPI Raporu');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'SMED METRİKLERİ VE VERİMLİLİK KAZANÇ DASHBOARDU';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Ayar Parametresi', 'Değer', 'Birim'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Mevcut Toplam Ayar Süresi', { formula: `= 'SMED Video ve Ayar Analizi'!D13 / 60` }, 'Dakika']);
        ws2.addRow(['Hedef Toplam Ayar Süresi', { formula: `= 'SMED Video ve Ayar Analizi'!F13 / 60` }, 'Dakika']);
        ws2.addRow(['Toplam Ayar Süresi İyileşme Oranı %', { formula: `=IF(B3>0, (B3-B4)/B3, 0)` }, '%']);
        ws2.addRow(['Dışsallaştırılan/Elenecek Adım Sayısı', { formula: `=COUNTIF('SMED Video ve Ayar Analizi'!H3:H12, "DIŞSALLAŞTIRILDI / ELENDİ")` }, 'Adım']);
        ws2.addRow(['Hızlandırılan Adım Sayısı', { formula: `=COUNTIF('SMED Video ve Ayar Analizi'!H3:H12, "HIZLANDIRILDI")` }, 'Adım']);
        ws2.addRow(['Vardiyada Kazanılan Toplam Süre', { formula: `=(B3-B4)*2` }, 'Dakika (2 Ayar/Vardiya)']);

        ws2.getRow(3).getCell(2).numFmt = '0.0';
        ws2.getRow(4).getCell(2).numFmt = '0.0';
        ws2.getRow(5).getCell(2).numFmt = '0.0%';
        ws2.getRow(6).getCell(2).numFmt = '#,##0';
        ws2.getRow(7).getCell(2).numFmt = '#,##0';
        ws2.getRow(8).getCell(2).numFmt = '0.0';

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
