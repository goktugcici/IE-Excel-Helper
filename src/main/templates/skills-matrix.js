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
        
        // SHEET 1: Yetkinlik Puan Tablosu
        const ws1 = wb.addWorksheet('Yetkinlik Matrisi');
        ws1.mergeCells('A1:J1');
        const t1 = ws1.getCell('A1');
        t1.value = 'ÇALIŞAN YETKİNLİK MATRİSİ (ILUO METODU)';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Çalışan Adı Soyadı', 'Bölüm / Rol', 'CNC Tornalama', 'Lazer Kesim', 
            'Abkant Büküm', 'Robot Kaynak', 'Manuel Montaj', 'Toplam Puan', 'Ortalama Seviye', 'Çoklu Beceri Oranı %'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const workers = [
            ['Ali Öztürk', 'CNC Operatörü', 4, 3, 2, 1, 1],
            ['Buse Yılmaz', 'Montaj Elemanı', 1, 1, 1, 2, 4],
            ['Cem Demir', 'Kaynak Teknisyeni', 2, 2, 3, 4, 2],
            ['Deniz Kaya', 'Çoklu Yetkinlik', 3, 3, 3, 3, 3],
            ['Emre Can', 'Abkant Bükümcü', 2, 1, 4, 2, 2]
        ];

        workers.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6],
                { formula: `=SUM(C${rowNum}:G${rowNum})` },
                { formula: `=AVERAGE(C${rowNum}:G${rowNum})` },
                { formula: `=COUNTIF(C${rowNum}:G${rowNum}, ">=3")/COUNTA(C${rowNum}:G${rowNum})` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(8).numFmt = '#,##0';
            r.getCell(9).numFmt = '0.0';
            r.getCell(10).numFmt = '0.0%';
            r.getCell(10).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + workers.length;
        ws1.addRow([
            'Genel Ortalama', '',
            { formula: `=AVERAGE(C3:C${sumRowNum-1})` },
            { formula: `=AVERAGE(D3:D${sumRowNum-1})` },
            { formula: `=AVERAGE(E3:E${sumRowNum-1})` },
            { formula: `=AVERAGE(F3:F${sumRowNum-1})` },
            { formula: `=AVERAGE(G3:G${sumRowNum-1})` },
            { formula: `=AVERAGE(H3:H${sumRowNum-1})` },
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` },
            { formula: `=AVERAGE(J3:J${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 3 && colIdx <= 7) cell.numFmt = '0.0';
            if (colIdx === 8) cell.numFmt = '0.0';
            if (colIdx === 9) cell.numFmt = '0.0';
            if (colIdx === 10) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Eğitim Takip Tablosu
        const ws2 = wb.addWorksheet('Eğitim ve Gelişim Takip');
        ws2.mergeCells('A1:F1');
        const t2 = ws2.getCell('A1');
        t2.value = 'PERSONEL EĞİTİM VE YETKİNLİK GELİŞİM PLANI';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Çalışan Adı', 'Eğitim Konusu', 'Planlanan Tarih', 'Gerçekleşen Tarih', 'Eğitim Süresi (Saat)', 'Eğitim Durumu'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Ali Öztürk', 'Robot Kaynak Temel Giriş', '01.06.2026', '03.06.2026', 8, 'TAMAMLANDI']);
        ws2.addRow(['Buse Yılmaz', 'Lazer Kesim ve İnce Sac Ayarları', '15.06.2026', '', 12, 'PLANLANDI']);
        ws2.addRow(['Cem Demir', 'CNC Torna Programlama', '10.06.2026', '12.06.2026', 16, 'TAMAMLANDI']);
        ws2.addRow(['Emre Can', 'Manuel Montaj Teknikleri', '20.06.2026', '', 4, 'PLANLANDI']);

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
