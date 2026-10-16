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
        
        // SHEET 1: Heijunka Dengeleme Çizelgesi
        const ws1 = wb.addWorksheet('Heijunka Planlama Çizelgesi');
        ws1.mergeCells('A1:K1');
        const t1 = ws1.getCell('A1');
        t1.value = 'HEİJUNKA ÜRETİM DENGELEME VE SLOT ÇİZELGELEME KUTUSU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Ürün Kodu', 'Ürün Adı', 'Günlük Talep (Adet)', 'Günlük Slot Sayısı', 
            'Slot Başına Adet', 'Slot 1 (08:00)', 'Slot 2 (10:00)', 'Slot 3 (13:00)', 'Slot 4 (15:00)', 
            'Toplam Planlanan', 'Plan Sapması'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const products = [
            ['P-101', 'Metal Şasi T-1', 160, 4, 40],
            ['P-102', 'Akıllı Sensör S-5', 80, 2, 40],
            ['P-103', 'Rulman Yatak Ünitesi', 120, 3, 40],
            ['P-104', 'Koruyucu Kapak K-1', 200, 4, 50],
            ['P-105', 'Komple Montaj Kiti', 40, 1, 40]
        ];

        products.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4],
                row[3] >= 1 ? row[4] : 0,
                row[3] >= 2 ? row[4] : 0,
                row[3] >= 3 ? row[4] : 0,
                row[3] >= 4 ? row[4] : 0,
                { formula: `=SUM(F${rowNum}:I${rowNum})` },
                { formula: `=J${rowNum}-C${rowNum}` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '#,##0';
            r.getCell(9).numFmt = '#,##0';
            r.getCell(10).numFmt = '#,##0';
            r.getCell(10).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(11).numFmt = '+#,##0;-#,##0;0';
            r.getCell(11).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + products.length;
        ws1.addRow([
            'Toplam Planlanan', '',
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=SUM(D3:D${sumRowNum-1})` }, '',
            { formula: `=SUM(F3:F${sumRowNum-1})` },
            { formula: `=SUM(G3:G${sumRowNum-1})` },
            { formula: `=SUM(H3:H${sumRowNum-1})` },
            { formula: `=SUM(I3:I${sumRowNum-1})` },
            { formula: `=SUM(J3:J${sumRowNum-1})` },
            { formula: `=SUM(K3:K${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([3, 4, 6, 7, 8, 9, 10, 11].includes(colIdx)) cell.numFmt = '#,##0';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Takt & Çizelgeleme Analizi
        const ws2 = wb.addWorksheet('Takt & Çizelgeleme Analizi');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'TAKT ZAMANI VE YÜK DENGELEME ANALİZİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Metrik / Parametre', 'Hesaplanan Değer', 'Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Vardiya Süresi (Saniye)', 28800, '8 saatlik net çalışma süresi']);
        ws2.addRow(['Toplam Günlük Talep (Adet)', { formula: `= 'Heijunka Planlama Çizelgesi'!C9` }, 'Tüm ürünlerin toplam talebi']);
        ws2.addRow(['Hattın Takt Zamanı (Saniye/Adet)', { formula: `=B3/B4` }, 'Müşteri talebini karşılamak için parça üretme hızı']);
        ws2.addRow(['Standart Çevrim Süresi (Saniye)', 35.0, 'Fiili ortalama proses çevrim süresi']);
        ws2.addRow(['Takt Uyum Durumu', { formula: `=B6<=B5` }, 'Çevrim süresi ile Takt zamanı karşılaştırması']);

        ws2.getRow(3).getCell(2).numFmt = '#,##0';
        ws2.getRow(4).getCell(2).numFmt = '#,##0';
        ws2.getRow(5).getCell(2).numFmt = '0.0';
        ws2.getRow(6).getCell(2).numFmt = '0.0';
        ws2.getRow(7).getCell(2).font = { name: 'Segoe UI', size: 10, bold: true };
        ws2.getRow(7).getCell(2).alignment = { horizontal: 'center' };

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
